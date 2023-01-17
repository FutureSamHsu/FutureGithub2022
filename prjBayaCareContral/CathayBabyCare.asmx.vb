Imports System.ComponentModel
Imports System.Web.Script.Services
Imports System.Web.Script.Serialization
Imports System.Web.Services
Imports System.Web.Services.Protocols
Imports Newtonsoft.Json
Imports Newtonsoft.Json.Linq
Imports MySql.Data.MySqlClient
Imports System.IO
Imports System.Net
Imports System.Web.Configuration
Imports System.Net.Http
Imports System.Net.Http.Headers


' 若要允許使用 ASP.NET AJAX 從指令碼呼叫此 Web 服務，請取消註解下列一行。
' <System.Web.Script.Services.ScriptService()> _
<System.Web.Services.WebService(Namespace:="http://api.future-center.com.tw/")>
<System.Web.Services.WebServiceBinding(ConformsTo:=WsiProfiles.BasicProfile1_1)>
<ToolboxItem(False)>
Public Class CathayBabyCare
    Inherits System.Web.Services.WebService
    Dim nmDefaultSettingNo As Int32 = 1
    Dim smLogFilePath As String = WebConfigurationManager.AppSettings("LogFilePath").ToString()
    Dim smDbIP As String = WebConfigurationManager.AppSettings("DbIp").ToString()
    Dim smForeignUrl As String = WebConfigurationManager.AppSettings("ForeignUrl").ToString()
    Dim smAppDomain As String = WebConfigurationManager.AppSettings("AppDomain").ToString()
    Dim smBabyDomain As String = WebConfigurationManager.AppSettings("BabyDomain").ToString()
    Dim smHostDomain As String = WebConfigurationManager.AppSettings("HostDomain").ToString()
    Dim smPhysicalPath As String = WebConfigurationManager.AppSettings("HostDomain").ToString()
    Dim smUrlPath As String = WebConfigurationManager.AppSettings("HostDomain").ToString()
    Dim smAreaNmae As String = WebConfigurationManager.AppSettings("AreaName").ToString()
    Dim smForeignMode As String = WebConfigurationManager.AppSettings("ForeignMode").ToString()
    <WebMethod(Description:="登入")>
    <ScriptMethod(UseHttpGet:=True, ResponseFormat:=ResponseFormat.Json)>
    Public Function A_01_Login(ByVal emp_sn As String, ByVal password As String) As String
        'sam CodeReview+LogFile 2022/01/04
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mLogin As New LoginModel
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[A_01_Login]" & "step1." & "[Input] :" & "emp_sn:" & emp_sn & ";" & "password:" & password)
            Dim adoConnection As New MySqlConnector.MySqlConnection
            '開啟資料庫連結
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                If String.IsNullOrEmpty(emp_sn) Or String.IsNullOrEmpty(password) Then '判斷登入帳號及密碼是否為空白
                    '回傳錯誤訊息
                    mLogin.returnstatus = 0
                    If GetMessagecode(adoConnection, "A01001", mMessage) Then
                        mLogin.returndescription = mMessage.messagename
                    Else
                        mLogin.returndescription = "帳號或密碼不可為空白"
                    End If

                ElseIf emp_sn.Trim = password.Trim Then '員工功號與密碼相同進入變更密碼
                    Dim mEmp As New employee_t
                    If GetEmployeeData(adoConnection, emp_sn, "", mEmp) Then
                        '回傳錯誤訊息
                        mLogin.returnstatus = 2
                        If GetMessagecode(adoConnection, "A01002", mMessage) Then
                            mLogin.returndescription = mMessage.messagename
                        Else
                            mLogin.returndescription = "登入帳號與密碼相同，請變更密碼"
                        End If

                    Else
                        '回傳錯誤訊息
                        mLogin.returnstatus = 0
                        If GetMessagecode(adoConnection, "A01003", mMessage) Then
                            mLogin.returndescription = mMessage.messagename
                        Else
                            mLogin.returndescription = "查無員工資料"
                        End If
                    End If
                Else
                    sSql = "SELECT * FROM employee_t WHERE employee_sn = '" & emp_sn & "' AND status=1 AND default_setting_no =" & nmDefaultSettingNo & " ORDER BY created_t Desc"
                    Dim adoEmp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoEmpDataSet As New DataSet
                    Dim nCount As Int32
                    adoEmp.Fill(adoEmpDataSet, "Employee")
                    nCount = adoEmpDataSet.Tables("Employee").Rows.Count
                    If nCount = 0 Then '判斷是否有該名員工
                        '回傳錯誤訊息
                        mLogin.returnstatus = 0
                        If GetMessagecode(adoConnection, "A01004", mMessage) Then
                            mLogin.returndescription = mMessage.messagename
                        Else
                            mLogin.returndescription = "無效的帳號"
                        End If

                    ElseIf nCount > 0 Then
                        Dim sDbPassword As String
                        sDbPassword = adoEmpDataSet.Tables("Employee").Rows(0)("password")
                        If decode(sDbPassword.Trim) <> password.Trim Then '判斷密碼是否正確
                            '回傳錯誤訊息
                            mLogin.returnstatus = 0
                            If GetMessagecode(adoConnection, "A01005", mMessage) Then
                                mLogin.returndescription = mMessage.messagename
                            Else
                                mLogin.returndescription = "登入密碼錯誤"
                            End If

                        Else '取得員工資料,員工群組,功能目錄第一層,功能目錄第二層,功能目錄第三層
                            '員工資料
                            mLogin.returnstatus = 1
                            If GetMessagecode(adoConnection, "A01006", mMessage) Then
                                mLogin.returndescription = mMessage.messagename
                            Else
                                mLogin.returndescription = "登入成功"
                            End If

                            mLogin.emp_sn = adoEmpDataSet.Tables("Employee").Rows(0)("employee_sn")
                            mLogin.emp_name = adoEmpDataSet.Tables("Employee").Rows(0)("name")
                            '場域名稱
                            Dim mDef As New default_setting_t
                            If GetDefaultSetting(adoConnection, adoEmpDataSet.Tables("Employee").Rows(0)("default_setting_no"), mDef) Then
                                mLogin.area_name = mDef.name
                            Else
                                mLogin.area_name = ""
                            End If
                            '員工群組
                            sSql = "SELECT * FROM emp_group_t WHERE employee_no = " & adoEmpDataSet.Tables("Employee").Rows(0)("no") & " ORDER BY department_no,dep_job_title_no"
                            Dim adoEmp_group As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoEmp_groupDataSet As New DataSet
                            adoEmp_group.Fill(adoEmp_groupDataSet, "Emp_group")
                            Dim mDep As New department_t
                            Dim mDepJob As New dep_job_title_t
                            If GetDepartment(adoConnection, adoEmp_groupDataSet.Tables("Emp_group").Rows(0)("department_no"), mDep) Then
                                mLogin.dep_name = mDep.department_name
                            Else
                                mLogin.dep_name = ""
                            End If
                            If GetDepJobTitle(adoConnection, adoEmp_groupDataSet.Tables("Emp_group").Rows(0)("dep_job_title_no"), mDepJob) Then
                                mLogin.job_name = mDepJob.job_name
                            Else
                                mLogin.job_name = ""
                            End If
                            '寫入登入emp_sign_t紀錄
                            sSql = "SELECT * FROM emp_sign_t WHERE no=0"
                            Dim adoDaEmpSign As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoDsEmpSign As New DataSet
                            Dim adoDataRowEmpSign As DataRow
                            Dim adoCbEmpSign As New MySqlConnector.MySqlCommandBuilder(adoDaEmpSign)
                            adoDaEmpSign.Fill(adoDsEmpSign, "EmpSign")
                            adoDaEmpSign.InsertCommand = adoCbEmpSign.GetInsertCommand()
                            adoDataRowEmpSign = adoDsEmpSign.Tables("EmpSign").NewRow
                            adoDataRowEmpSign("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowEmpSign("employee_no") = adoEmpDataSet.Tables("Employee").Rows(0)("no")
                            adoDataRowEmpSign("sign_type") = 0
                            adoDsEmpSign.Tables("EmpSign").Rows.Add(adoDataRowEmpSign)
                            adoDaEmpSign.Update(adoDsEmpSign.Tables("EmpSign"))
                            adoDsEmpSign.Tables("EmpSign").AcceptChanges()
                            'Set Nothing Dispose
                            adoEmp_groupDataSet.Dispose()
                            adoEmp_group.Dispose()
                            adoCbEmpSign.Dispose()
                            adoDaEmpSign.Dispose()
                            adoEmp_groupDataSet = Nothing
                            adoEmp_group = Nothing
                            adoCbEmpSign = Nothing
                            adoDaEmpSign = Nothing
                            Call WriteLogFile(smLogFilePath, "[A_01_Login]" & "step2." & "[Set Nothing] :" & "adoEmp_groupDataSet" & ";" & "adoEmp_group" & ";" & "adoCbEmpSign" & ";" & "adoDaEmpSign")
                        End If
                    End If
                    'Set Nothing Dispose
                    adoEmpDataSet.Dispose()
                    adoEmp.Dispose()
                    adoEmpDataSet = Nothing
                    adoEmp = Nothing
                    Call WriteLogFile(smLogFilePath, "[A_01_Login]" & "step2." & "[Set Nothing] :" & "adoEmpDataSet" & ";" & "adoEmp")
                End If
            Else
                mLogin.returnstatus = 0
                If GetMessagecode(adoConnection, "MESG001", mMessage) Then
                    mLogin.returndescription = mMessage.messagename
                Else
                    mLogin.returndescription = "資料庫開啟失敗"
                End If

            End If
            Call WriteLogFile(smLogFilePath, "[A_01_Login]" & "step3." & "[Return String] :" & JsonConvert.SerializeObject(mLogin))
            adoConnection.Close()
            adoConnection.Dispose()
            adoConnection = Nothing
            Call WriteLogFile(smLogFilePath, "[A_01_Login]" & "step4." & ";" & "[CloseDb] :" & "adoConnection")
            Return JsonConvert.SerializeObject(mLogin)
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[A_01_Login]" & "[Exception] :" & "emp_sn:" & emp_sn & ";" & "password:" & password & ";" & ex.Message)
            mLogin.returnstatus = 0
            mLogin.returndescription = "登入異常,請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mLogin)
        End Try

    End Function
    <WebMethod(Description:="登出")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function A_02_Signout(ByVal emp_sn As String) As String
        'sam CodeReview+LogFile 2022/01/04
        '變數宣告
        Dim sSql As String
        Dim mSignout As New SignoutModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[A_02_Signout]" & "step1." & "[Input] :" & "emp_sn:" & emp_sn)
            If String.IsNullOrEmpty(emp_sn) Then
                mSignout.returnstatus = 0
                mSignout.returndescription = "請輸入員工帳號"
            Else
                '開啟資料庫連結
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    '登出
                    '判斷是否有該名員工
                    sSql = "SELECT * FROM employee_t WHERE employee_sn = '" & emp_sn & "' AND default_setting_no =" & nmDefaultSettingNo
                    Dim adoEmp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoEmpDataSet As New DataSet
                    Dim nCount As Int32
                    adoEmp.Fill(adoEmpDataSet, "Employee")
                    nCount = adoEmpDataSet.Tables("Employee").Rows.Count
                    If nCount = 0 Then
                        mSignout.returnstatus = 0
                        If GetMessagecode(adoConnection, "A02001", mMessage) Then
                            mSignout.returndescription = mMessage.messagename
                        Else
                            mSignout.returndescription = "無效的帳號"
                        End If
                    Else
                        '寫入員工登出紀錄
                        sSql = "SELECT * FROM emp_sign_t WHERE no=0"
                        Dim adoDaEmpSign As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsEmpSign As New DataSet
                        Dim adoDataRowEmpSign As DataRow
                        Dim adoCbEmpSign As New MySqlConnector.MySqlCommandBuilder(adoDaEmpSign)
                        adoDaEmpSign.Fill(adoDsEmpSign, "EmpSign")
                        adoDaEmpSign.InsertCommand = adoCbEmpSign.GetInsertCommand()
                        adoDataRowEmpSign = adoDsEmpSign.Tables("EmpSign").NewRow
                        adoDataRowEmpSign("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowEmpSign("employee_no") = adoEmpDataSet.Tables("Employee").Rows(0)("no")
                        adoDataRowEmpSign("sign_type") = 1
                        adoDsEmpSign.Tables("EmpSign").Rows.Add(adoDataRowEmpSign)
                        adoDaEmpSign.Update(adoDsEmpSign.Tables("EmpSign"))
                        adoDsEmpSign.Tables("EmpSign").AcceptChanges()
                        mSignout.returnstatus = 1
                        If GetMessagecode(adoConnection, "A02002", mMessage) Then
                            mSignout.returndescription = mMessage.messagename
                        Else
                            mSignout.returndescription = "登出成功"
                        End If
                        'Set Nothing Dispose
                        adoDaEmpSign.Dispose()
                        adoDsEmpSign.Dispose()
                        adoCbEmpSign.Dispose()
                        adoDaEmpSign = Nothing
                        adoDsEmpSign = Nothing
                        adoCbEmpSign = Nothing
                        Call WriteLogFile(smLogFilePath, "[A_02_Signout]" & "step2." & "[Set Nothing] :" & "adoDaEmpSign" & ";" & "adoDsEmpSign" & ";" & "adoCbEmpSign")
                    End If
                    adoEmpDataSet.Dispose()
                    adoEmpDataSet = Nothing
                    adoEmp.Dispose()
                    adoEmp = Nothing
                    Call WriteLogFile(smLogFilePath, "[A_02_Signout]" & "step2." & "[Set Nothing] :" & "adoEmpDataSet" & ";" & "adoEmp")
                Else
                    mSignout.returnstatus = 0
                    If GetMessagecode(adoConnection, "MESG001", mMessage) Then
                        mSignout.returndescription = mMessage.messagename
                    Else
                        mSignout.returndescription = "資料庫開啟失敗"
                    End If
                End If
            End If
            Call WriteLogFile(smLogFilePath, "[A_02_Signout]" & "step3." & "[Return String] :" & JsonConvert.SerializeObject(mSignout))
            '關閉資料庫
            adoConnection.Close()
            adoConnection.Dispose()
            adoConnection = Nothing
            Call WriteLogFile(smLogFilePath, "[A_02_Signout]" & "step4." & "[CloseDb] :" & "adoConnection")
            Return JsonConvert.SerializeObject(mSignout)
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[A_02_Signout]" & "[Exception] :" & "emp_sn:" & emp_sn & ";" & ex.Message)
            mSignout.returnstatus = 0
            mSignout.returndescription = "登出異常,請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mSignout)
        End Try
    End Function
    <WebMethod(Description:="變更密碼")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function A_03_SetEmpPwd(emp_sn As String, oldpassword As String, newpassword As String) As String
        'sam CodeReview+LogFile 2022/01/04
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[A_03_SetEmpPwd]" & "step1." & "[Input] :" & "emp_sn:" & emp_sn & ";" & "oldpassword:" & oldpassword & ";" & "newpassword:" & newpassword)
            '判斷欄位合理性
            If String.IsNullOrEmpty(emp_sn) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "請輸入員工帳號"
            ElseIf String.IsNullOrEmpty(oldpassword) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "請輸入舊密碼"
            ElseIf String.IsNullOrEmpty(newpassword) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "請輸入新密碼"
            Else
                '變更密碼
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim mEmp As New employee_t
                    If GetEmployeeData(adoConnection, emp_sn, "", mEmp) Then
                        If decode(mEmp.password) <> oldpassword.Trim Then
                            mReturn.returnstatus = 0
                            If GetMessagecode(adoConnection, "A03001", mMessage) Then
                                mReturn.returndescription = mMessage.messagename
                            Else
                                mReturn.returndescription = "舊密碼驗證錯誤"
                            End If
                        Else
                            '變更密碼
                            Dim sSql As String
                            sSql = "SELECT * FROM employee_t WHERE employee_sn ='" & emp_sn & "' AND default_setting_no =" & nmDefaultSettingNo
                            Dim adoDaEmp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoDsEmp As New DataSet
                            Dim adoDataRowEmp As DataRow
                            Dim adoCbEmp As New MySqlConnector.MySqlCommandBuilder(adoDaEmp)
                            adoDaEmp.Fill(adoDsEmp, "employee_t")
                            adoDaEmp.UpdateCommand = adoCbEmp.GetUpdateCommand
                            adoDataRowEmp = adoDsEmp.Tables("employee_t").Rows(0)
                            adoDataRowEmp("password") = encode(newpassword)
                            adoDataRowEmp("description") = "使用者變更密碼"
                            adoDataRowEmp("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDaEmp.Update(adoDsEmp.Tables("employee_t"))
                            adoDsEmp.Tables("employee_t").AcceptChanges()
                            'Set Nothing Dispose
                            adoDaEmp.Dispose()
                            adoDsEmp.Dispose()
                            adoCbEmp.Dispose()
                            adoDaEmp = Nothing
                            adoDsEmp = Nothing
                            adoCbEmp = Nothing
                            Call WriteLogFile(smLogFilePath, "[A_03_SetEmpPwd]" & "step2." & "[變更密碼 Set Nothing] :" & "adoEmpDataSet" & ";" & "adoDaEmp" & ";" & "adoDsEmp" & ";" & "adoCbEmp")
                            '新增備註資料
                            sSql = "SELECT * FROM desc_employee_t WHERE no = 0"
                            Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoDsDesc As New DataSet
                            Dim adoDataRowDesc As DataRow
                            Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                            adoDaDesc.Fill(adoDsDesc, "desc_employee_t")
                            adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                            adoDataRowDesc = adoDsDesc.Tables("desc_employee_t").NewRow
                            adoDataRowDesc("description") = "使用者變更密碼"
                            adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowDesc("employee_num") = mEmp.no
                            adoDataRowDesc("employee_no") = mEmp.no
                            adoDsDesc.Tables("desc_employee_t").Rows.Add(adoDataRowDesc)
                            adoDaDesc.Update(adoDsDesc.Tables("desc_employee_t"))
                            adoDsDesc.Tables("desc_employee_t").AcceptChanges()

                            mReturn.returnstatus = 1
                            If GetMessagecode(adoConnection, "A03002", mMessage) Then
                                mReturn.returndescription = mMessage.messagename
                            Else
                                mReturn.returndescription = "變更密碼完成"
                            End If
                            'Set Nothing Dispose
                            adoDaDesc.Dispose()
                            adoDsDesc.Dispose()
                            adoCbDesc.Dispose()
                            adoDaDesc = Nothing
                            adoDsDesc = Nothing
                            adoCbDesc = Nothing
                            Call WriteLogFile(smLogFilePath, "[A_03_SetEmpPwd]" & "step3." & "[新增備註資料 Set Nothing] :" & "adoDaDesc" & ";" & "adoDsDesc" & ";" & "adoDsEmp" & ";" & "adoCbDesc")
                        End If
                    Else
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無員工資料" 'M0007
                    End If
                Else
                    mReturn.returnstatus = 0
                    If GetMessagecode(adoConnection, "MESG001", mMessage) Then
                        mReturn.returndescription = mMessage.messagename
                    Else
                        mReturn.returndescription = "資料庫開啟失敗" 'M0002
                    End If
                End If

            End If
            Call WriteLogFile(smLogFilePath, "[A_03_SetEmpPwd]" & "step4." & "[Return String] :" & JsonConvert.SerializeObject(mReturn))
            '關閉資料庫
            adoConnection.Close()
            adoConnection.Dispose()
            adoConnection = Nothing

            Call WriteLogFile(smLogFilePath, "[A_03_SetEmpPwd]" & "step5." & "[CloseDb] :" & "adoConnection")
            Return JsonConvert.SerializeObject(mReturn)
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[A_03_SetEmpPwd]" & "[Exception] :" & "emp_sn:" & emp_sn & ";" & "oldpassword:" & oldpassword & ";" & "newpassword:" & newpassword & ";" & ex.Message)
            mReturn.returnstatus = 0
            mReturn.returndescription = "變更密碼異常,請聯絡維護工程師" 'M0004
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得登入者權限")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function A_04_GetEmpFnGrp(emp_sn As String) As String
        'sam CodeReview+LogFile 2022/01/04
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mEmpFnGrp As New GetEmpFnGrpModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[A_04_GetEmpFnGrp]" & "step1." & "[Input] :" & "emp_sn:" & emp_sn)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(emp_sn) Then
                mEmpFnGrp.returnstatus = 0
                mEmpFnGrp.returndescription = "請輸入員工帳號"
                Call WriteLogFile(smLogFilePath, "[A_04_GetEmpFnGrp]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mEmpFnGrp))
                Return JsonConvert.SerializeObject(mEmpFnGrp)
            Else
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    '取得員工資料
                    Dim mEmp As New employee_t
                    If GetEmployeeData(adoConnection, emp_sn, "", mEmp) Then
                        mEmpFnGrp.emp_sn = mEmp.employee_sn
                        '取得員工群組資料
                        Dim mEmpgrp As New emp_group_t
                        If GetEmp_group(adoConnection, mEmp.no, mEmpgrp) Then
                            '取得登入者權限
                            '取得第一層功能群組名稱 level 1
                            sSql = "SELECT * FROM fn_group_sub_t WHERE dep_job_title_no=" & mEmpgrp.dep_job_title_no & " AND permission=1 ORDER BY fn_group_no"
                            Dim adoFn_group As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoFn_grouppDataSet As New DataSet
                            Dim nFn_groupCount As Int32
                            adoFn_group.Fill(adoFn_grouppDataSet, "fn_group_t")
                            Dim mFn_group As New List(Of fn_groupModel)
                            nFn_groupCount = adoFn_grouppDataSet.Tables("fn_group_t").Rows.Count
                            For ni = 0 To nFn_groupCount - 1
                                '功能群組設定 level 2
                                sSql = "SELECT * FROM fn_page_sub_t WHERE dep_job_title_no = " & mEmpgrp.dep_job_title_no & " AND fn_group_no = " & adoFn_grouppDataSet.Tables("fn_group_t").Rows(ni)("fn_group_no") & " AND permission=1 ORDER BY fn_page_no"
                                Dim adoFn_page As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoFn_pageDataSet As New DataSet
                                Dim nFn_pageCount As Int32
                                Dim mFn_page As New List(Of fn_pageModel)
                                adoFn_page.Fill(adoFn_pageDataSet, "fn_page_t")
                                nFn_pageCount = adoFn_pageDataSet.Tables("fn_page_t").Rows.Count
                                For nj = 0 To nFn_pageCount - 1
                                    '功能群組設定 level 3
                                    sSql = "SELECT * FROM fn_list_sub_t WHERE dep_job_title_no = " & mEmpgrp.dep_job_title_no & " AND fn_group_no = " & adoFn_grouppDataSet.Tables("fn_group_t").Rows(ni)("fn_group_no") & " AND function_page_no = " & adoFn_pageDataSet.Tables("fn_page_t").Rows(nj)("fn_page_no") & " AND permission=1 ORDER BY fn_list_no"
                                    Dim adoFn_list As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                    Dim adoFn_listDataSet As New DataSet
                                    Dim nFn_listCount As Int32
                                    Dim mFn_list As New List(Of fn_listModel)
                                    adoFn_list.Fill(adoFn_listDataSet, "fn_list_t")
                                    nFn_listCount = adoFn_listDataSet.Tables("fn_list_t").Rows.Count
                                    For nk = 0 To nFn_listCount - 1
                                        Dim mFnList As New fn_list_t
                                        If GetFnList(adoConnection, adoFn_listDataSet.Tables("fn_list_t").Rows(nk)("fn_list_no"), mFnList) Then
                                            mFn_list.Add(New fn_listModel() With {
                                                .fn_list_no = adoFn_listDataSet.Tables("fn_list_t").Rows(nk)("fn_list_no"),
                                                .fn_list_name = mFnList.fn_list_name
                                                })
                                        End If
                                    Next
                                    Dim mFnPage As New fn_page_t
                                    If GetFnPage(adoConnection, adoFn_pageDataSet.Tables("fn_page_t").Rows(nj)("fn_page_no"), mFnPage) Then
                                        mFn_page.Add(New fn_pageModel() With {
                                                  .fn_page_no = adoFn_pageDataSet.Tables("fn_page_t").Rows(nj)("fn_page_no"),
                                                  .fn_page_name = mFnPage.fn_page_name,
                                                  .fn_list = mFn_list
                                                  })
                                    End If
                                    adoFn_list.Dispose()
                                    adoFn_listDataSet.Dispose()
                                    adoFn_list = Nothing
                                    adoFn_listDataSet = Nothing
                                    Call WriteLogFile(smLogFilePath, "[A_04_GetEmpFnGrp]" & "step2." & "[Fn_List Set Nothing] :" & "adoFn_list" & ";" & "adoFn_listDataSet")
                                Next
                                Dim mFnGrp As New fn_group_t
                                If GetFnGroup(adoConnection, adoFn_grouppDataSet.Tables("fn_group_t").Rows(ni)("fn_group_no"), mFnGrp) Then
                                    mFn_group.Add(New fn_groupModel() With {
                                                  .fn_group_no = adoFn_grouppDataSet.Tables("fn_group_t").Rows(ni)("fn_group_no"),
                                                  .fn_group_name = mFnGrp.group_name,
                                                  .fn_page = mFn_page
                                                  })
                                End If
                                adoFn_page.Dispose()
                                adoFn_pageDataSet.Dispose()
                                adoFn_page = Nothing
                                adoFn_pageDataSet = Nothing
                                Call WriteLogFile(smLogFilePath, "[A_04_GetEmpFnGrp]" & "step3." & "[Fn_Page Set Nothing] :" & "adoFn_page" & ";" & "adoFn_pageDataSet")
                            Next
                            mEmpFnGrp.returnstatus = 1
                            If GetMessagecode(adoConnection, "MESG002", mMessage) Then
                                mEmpFnGrp.returndescription = mMessage.messagename
                            Else
                                mEmpFnGrp.returndescription = "成功"
                            End If
                            mEmpFnGrp.fn_group = mFn_group
                            'Set Nothing Dispose
                            adoFn_group.Dispose()
                            adoFn_grouppDataSet.Dispose()
                            adoFn_group = Nothing
                            adoFn_grouppDataSet = Nothing
                            Call WriteLogFile(smLogFilePath, "[A_04_GetEmpFnGrp]" & "step4." & "[Fn_Group Set Nothing] :" & "adoFn_group" & ";" & "adoFn_grouppDataSet")
                        Else
                            mEmpFnGrp.returnstatus = 0
                            If GetMessagecode(adoConnection, "A04001", mMessage) Then
                                mEmpFnGrp.returndescription = mMessage.messagename
                            Else
                                mEmpFnGrp.returndescription = "查無員工所屬部門資料"
                            End If
                        End If
                    Else
                        mEmpFnGrp.returnstatus = 0
                        If GetMessagecode(adoConnection, "A04002", mMessage) Then
                            mEmpFnGrp.returndescription = mMessage.messagename
                        Else
                            mEmpFnGrp.returndescription = "查無員工資料" 'M0007
                        End If
                    End If
                Else
                    mEmpFnGrp.returnstatus = 0
                    If GetMessagecode(adoConnection, "MESG001", mMessage) Then
                        mEmpFnGrp.returndescription = mMessage.messagename
                    Else
                        mEmpFnGrp.returndescription = "資料庫開啟失敗"
                    End If
                End If
            End If
            Call WriteLogFile(smLogFilePath, "[A_04_GetEmpFnGrp]" & "step5." & "[Return String] :" & JsonConvert.SerializeObject(mEmpFnGrp))
            adoConnection.Close()
            adoConnection.Dispose()
            adoConnection = Nothing
            Call WriteLogFile(smLogFilePath, "[A_04_GetEmpFnGrp]" & "step6." & "[CloseDb] :" & "adoConnection")
            Return JsonConvert.SerializeObject(mEmpFnGrp)

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[A_04_GetEmpFnGrp]" & "[Exception] :" & "emp_sn:" & emp_sn & ";" & ex.Message)
            mEmpFnGrp.returnstatus = 0
            mEmpFnGrp.returndescription = "取得權限異常,請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mEmpFnGrp)
        End Try
    End Function
    <WebMethod(Description:="取得員工資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function B_01_GetEmployee(dep_name As String, job_name As String, emp_name As String, emp_sn As String) As String
        'sam CodeReview+LogFile 2022/01/04
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mEmployeeList As New GetEmployeeModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[B_01_GetEmployee]" & "step1." & "[Input] :" & "dep_name:" & dep_name & ";" & "job_name:" & job_name & ";" & "emp_name:" & emp_name & ";" & "emp_sn:" & emp_sn)
            If String.IsNullOrEmpty(dep_name) And String.IsNullOrEmpty(job_name) And String.IsNullOrEmpty(emp_name) And String.IsNullOrEmpty(emp_sn) Then
                mEmployeeList.returnstatus = 0
                mEmployeeList.returndescription = "查詢條件錯誤，請輸入查詢條件"
                Call WriteLogFile(smLogFilePath, "[B_01_GetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mEmployeeList))
                Return JsonConvert.SerializeObject(mEmployeeList)
            Else
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    '組合查詢條件
                    If String.IsNullOrEmpty(dep_name) = False And dep_name.Trim <> "ALL" Then
                        Dim mDep As New department_t
                        If GetDepartment(adoConnection, dep_name.Trim, mDep) Then
                            sSqlWhere = sSqlWhere & " AND department_no=" & mDep.no
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mEmployeeList.returnstatus = 0
                            If GetMessagecode(adoConnection, "B01001", mMessage) Then
                                mEmployeeList.returndescription = mMessage.messagename
                            Else
                                mEmployeeList.returndescription = "查無部門名稱"
                            End If

                            Call WriteLogFile(smLogFilePath, "[B_01_GetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mEmployeeList))
                            Return JsonConvert.SerializeObject(mEmployeeList)
                        End If
                    End If
                    If String.IsNullOrEmpty(job_name) = False Then
                        Dim mJob As New dep_job_title_t
                        If GetDepJobTitle(adoConnection, job_name.Trim, mJob) Then
                            sSqlWhere = sSqlWhere & " AND dep_job_title_no=" & mJob.no
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mEmployeeList.returnstatus = 0
                            If GetMessagecode(adoConnection, "B01002", mMessage) Then
                                mEmployeeList.returndescription = mMessage.messagename
                            Else
                                mEmployeeList.returndescription = "查無職務名稱" 'M0013
                            End If

                            Call WriteLogFile(smLogFilePath, "[B_01_GetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mEmployeeList))
                            Return JsonConvert.SerializeObject(mEmployeeList)
                        End If
                    End If
                    If String.IsNullOrEmpty(emp_sn) = False Then
                        Dim mEmp As New employee_t
                        If GetEmployeeData(adoConnection, emp_sn, "", mEmp) Then
                            sSqlWhere = sSqlWhere & " AND employee_no=" & mEmp.no
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mEmployeeList.returnstatus = 0
                            If GetMessagecode(adoConnection, "B01003", mMessage) Then
                                mEmployeeList.returndescription = mMessage.messagename
                            Else
                                mEmployeeList.returndescription = "查無員工資料"
                            End If
                            Call WriteLogFile(smLogFilePath, "[B_01_GetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mEmployeeList))
                            Return JsonConvert.SerializeObject(mEmployeeList)
                        End If
                    End If
                    If String.IsNullOrEmpty(emp_name) = False Then
                        'employee_t 取得 like no 資料
                        sSql = "SELECT no FROM employee_t WHERE name like '%" & emp_name.Trim & "%'"
                        Dim adoEmp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoEmpDataSet As New DataSet
                        Dim nEmpCount As Int32
                        adoEmp.Fill(adoEmpDataSet, "employee_t")
                        nEmpCount = adoEmpDataSet.Tables("employee_t").Rows.Count
                        If nEmpCount = 0 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mEmployeeList.returnstatus = 0
                            If GetMessagecode(adoConnection, "B01003", mMessage) Then
                                mEmployeeList.returndescription = mMessage.messagename
                            Else
                                mEmployeeList.returndescription = "查無員工資料"
                            End If
                            Call WriteLogFile(smLogFilePath, "[B_01_GetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mEmployeeList))
                            Return JsonConvert.SerializeObject(mEmployeeList)
                        Else
                            Dim sTemp As String = ""
                            For ni = 0 To nEmpCount - 1
                                If ni = nEmpCount - 1 Then
                                    sTemp = sTemp & adoEmpDataSet.Tables("employee_t").Rows(ni)("no")
                                Else
                                    sTemp = sTemp & adoEmpDataSet.Tables("employee_t").Rows(ni)("no") & ","
                                End If
                            Next
                            sSqlWhere = sSqlWhere & " AND employee_no in (" & sTemp & ")"
                        End If
                    End If
                    sSql = "SELECT * FROM emp_group_t WHERE 0=0 " & sSqlWhere
                    sSql = sSql + " ORDER BY department_no,dep_job_title_no"
                    Dim adoEmpGrp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoEmpGrpDataSet As New DataSet
                    Dim nEmpGrpCount As Int32
                    adoEmpGrp.Fill(adoEmpGrpDataSet, "emp_group_t")
                    nEmpGrpCount = adoEmpGrpDataSet.Tables("emp_group_t").Rows.Count
                    If nEmpGrpCount = 0 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mEmployeeList.returnstatus = 0
                        If GetMessagecode(adoConnection, "B01003", mMessage) Then
                            mEmployeeList.returndescription = mMessage.messagename
                        Else
                            mEmployeeList.returndescription = "查無員工所屬部門資料"
                        End If

                        Call WriteLogFile(smLogFilePath, "[B_01_GetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mEmployeeList))
                        Return JsonConvert.SerializeObject(mEmployeeList)
                    Else
                        Dim mEmplst As New List(Of employeelistModel)
                        Dim bTempFlag As Boolean
                        For ni = 0 To nEmpGrpCount - 1
                            '取得部門資料
                            Dim mNewDep As New department_t
                            bTempFlag = GetDepartment(adoConnection, adoEmpGrpDataSet.Tables("emp_group_t").Rows(ni)("department_no"), mNewDep)
                            '取得職務資料
                            Dim mNewJob As New dep_job_title_t
                            bTempFlag = GetDepJobTitle(adoConnection, adoEmpGrpDataSet.Tables("emp_group_t").Rows(ni)("dep_job_title_no"), mNewJob)
                            '取得員工資料
                            Dim mNewEmp As New employee_t
                            bTempFlag = GetEmployeeData(adoConnection, adoEmpGrpDataSet.Tables("emp_group_t").Rows(ni)("employee_no"), mNewEmp)
                            '取得平台權限資料(L1)
                            Dim FnString As String = ""
                            sSql = "SELECT * FROM fn_group_sub_t WHERE permission=1 
                                    AND dep_job_title_no = " & adoEmpGrpDataSet.Tables("emp_group_t").Rows(ni)("dep_job_title_no") & " ORDER BY no"
                            Dim adoFn_group As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoFn_grouppDataSet As New DataSet
                            Dim nFn_groupCount As Int32
                            adoFn_group.Fill(adoFn_grouppDataSet, "Fn_group")
                            nFn_groupCount = adoFn_grouppDataSet.Tables("Fn_group").Rows.Count
                            For ln = 0 To nFn_groupCount - 1
                                Dim mFnGrp As New fn_group_t
                                If GetFnGroup(adoConnection, adoFn_grouppDataSet.Tables("Fn_group").Rows(ln)("fn_group_no"), mFnGrp) Then
                                    FnString = FnString & mFnGrp.group_name & ";"
                                End If
                            Next
                            ''取得門禁權限資料
                            Dim AccString As String = ""
                            mEmplst.Add(New employeelistModel() With {
                                        .dep_name = mNewDep.department_name,
                                        .job_name = mNewJob.job_name,
                                        .emp_sn = mNewEmp.employee_sn,
                                        .emp_name = mNewEmp.name,
                                        .access_card_no = mNewEmp.access_card_no.Trim,
                                        .emp_status = mNewEmp.status,
                                        .fnlist = FnString,
                                        .acclist = AccString
                                        })
                        Next
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mEmployeeList.returnstatus = 1
                        If GetMessagecode(adoConnection, "MESG002", mMessage) Then
                            mEmployeeList.returndescription = mMessage.messagename
                        Else
                            mEmployeeList.returndescription = "成功"
                        End If
                        mEmployeeList.employeelist = mEmplst
                        Call WriteLogFile(smLogFilePath, "[B_01_GetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mEmployeeList))
                        Return JsonConvert.SerializeObject(mEmployeeList)
                    End If
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mEmployeeList.returnstatus = 0
                    If GetMessagecode(adoConnection, "MESG001", mMessage) Then
                        mEmployeeList.returndescription = mMessage.messagename
                    Else
                        mEmployeeList.returndescription = "開啟資料庫失敗"
                    End If
                    Call WriteLogFile(smLogFilePath, "[B_01_GetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mEmployeeList))
                    Return JsonConvert.SerializeObject(mEmployeeList)
                End If
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[B_01_GetEmployee]" & "[Exception] :" & "dep_name:" & dep_name & ";" & "job_name:" & job_name & ";" & "emp_name:" & emp_name & ";" & "emp_sn:" & emp_sn & ";" & ex.Message)
            mEmployeeList.returnstatus = 0
            mEmployeeList.returndescription = "取得員工資料異常,請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mEmployeeList)
        End Try
    End Function
    <WebMethod(Description:="編輯員工資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function B_02_SetEmployee(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        'wsWeakControl.Timeout = 200
        Try
            Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料，不可為空白"
                Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                '判斷編輯動作
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式" 'M1017
                    Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    '判斷欄位空值判斷
                    If String.IsNullOrEmpty(objJoson("emp_name")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "員工姓名錯誤，請輸入員工姓名" 'M1004
                        Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("emp_sn")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "員工工號錯誤，請輸入員工工號" 'M1005
                        Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("dep_name")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "部門名稱錯誤，請輸入正確的部門名稱" 'M1006
                        Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("job_name")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "職務名稱錯誤，請輸入職務名稱" 'M1007
                        Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("access_card_no")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "門禁卡號錯誤，請輸入門禁卡號" 'M1008
                        Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("emp_status")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "員工狀態錯誤，請輸入正確的員工狀態" 'M1020
                        Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("emp_num")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無操作員工工號" 'M0014
                        Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If objJoson("operatemode").ToString = "U" And String.IsNullOrEmpty(objJoson("emp_sn")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "員工工號錯誤，請輸入員工工號" 'M1005
                        Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    '取得編輯資料
                    Dim mSeEmpData As New SetEmployeeModel
                    mSeEmpData.operatemode = objJoson("operatemode")
                    mSeEmpData.emp_sn = objJoson("emp_sn")
                    mSeEmpData.emp_name = objJoson("emp_name")
                    mSeEmpData.dep_name = objJoson("dep_name")
                    mSeEmpData.job_name = objJoson("job_name")
                    mSeEmpData.access_card_no = objJoson("access_card_no")
                    mSeEmpData.emp_status = objJoson("emp_status")
                    mSeEmpData.emp_desc = objJoson("emp_desc")
                    mSeEmpData.emp_num = objJoson("emp_num")
                    adoConnection.ConnectionString = DbConString(smDbIP)
                    adoConnection.Open()
                    If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                        '欄位合理性判斷
                        Dim mDepChk As New department_t
                        If GetDepartment(adoConnection, mSeEmpData.dep_name, mDepChk) = False Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            If GetMessagecode(adoConnection, "B02001", mMessage) Then
                                mReturn.returndescription = mMessage.messagename
                            Else
                                mReturn.returndescription = "部門名稱錯誤，請輸入正確的部門名稱"
                            End If
                            Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                        Dim mJobChk As New dep_job_title_t
                        If GetDepJobTitle(adoConnection, mSeEmpData.job_name, mJobChk) = False Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            If GetMessagecode(adoConnection, "B02002", mMessage) Then
                                mReturn.returndescription = mMessage.messagename
                            Else
                                mReturn.returndescription = "職務名稱錯誤，請輸入職務名稱"
                            End If
                            Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                        Dim mEmpLogin As New employee_t
                        If GetEmployeeData(adoConnection, mSeEmpData.emp_num, "", mEmpLogin) = False Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            If GetMessagecode(adoConnection, "B02003", mMessage) Then
                                mReturn.returndescription = mMessage.messagename
                            Else
                                mReturn.returndescription = "員工工號錯誤，請輸入員工工號"
                            End If
                            Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                        If mSeEmpData.emp_status < 0 And mSeEmpData.emp_status > 1 Then
                            mReturn.returnstatus = 0
                            If GetMessagecode(adoConnection, "B02004", mMessage) Then
                                mReturn.returndescription = mMessage.messagename
                            Else
                                mReturn.returndescription = "員工狀態錯誤，請輸入正確的員工狀態"
                            End If
                            Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                        If Len(mSeEmpData.access_card_no.Trim) <> 11 Then
                            mReturn.returnstatus = 0
                            If GetMessagecode(adoConnection, "B02005", mMessage) Then
                                mReturn.returndescription = mMessage.messagename
                            Else
                                mReturn.returndescription = "門禁卡號格式錯誤：共11碼含分隔符號，範例 12345:12345"
                            End If
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing

                            Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                        Dim mEmpChk As New employee_t
                        If objJoson("operatemode").ToString = "U" Then
                            If GetEmployeeData(adoConnection, mSeEmpData.emp_sn, "", mEmpChk) = False Then
                                mReturn.returnstatus = 0
                                If GetMessagecode(adoConnection, "B02003", mMessage) Then
                                    mReturn.returndescription = mMessage.messagename
                                Else
                                    mReturn.returndescription = "員工工號錯誤，請輸入員工工號" 'M1005
                                End If
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing

                                Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                        ElseIf objJoson("operatemode").ToString = "C" Then
                            If GetEmployeeData(adoConnection, mSeEmpData.emp_sn, "", mEmpChk) Then
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                If GetMessagecode(adoConnection, "B02006", mMessage) Then
                                    mReturn.returndescription = mMessage.messagename
                                Else
                                    mReturn.returndescription = "新增失敗：員工資料已存在"
                                End If
                                Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                        End If
                        Dim sSql As String
                        '取得員工資料
                        If mSeEmpData.operatemode = "C" Then
                            sSql = "SELECT * FROM employee_t WHERE no =0"
                        Else
                            sSql = "SELECT * FROM employee_t WHERE employee_sn ='" & mSeEmpData.emp_sn.Trim & "'"
                        End If
                        Dim adoDaEmp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsEmp As New DataSet
                        Dim adoDataRowEmp As DataRow
                        Dim adoCbEmp As New MySqlConnector.MySqlCommandBuilder(adoDaEmp)
                        adoDaEmp.Fill(adoDsEmp, "employee_t")
                        Dim nEmpCnt As Long = adoDsEmp.Tables("employee_t").Rows.Count
                        If mSeEmpData.operatemode = "C" Then
                            '新增員工資料
                            adoDaEmp.InsertCommand = adoCbEmp.GetInsertCommand()
                            adoDataRowEmp = adoDsEmp.Tables("employee_t").NewRow
                            adoDataRowEmp("employee_sn") = mSeEmpData.emp_sn
                            adoDataRowEmp("name") = mSeEmpData.emp_name
                            adoDataRowEmp("access_card_no") = mSeEmpData.access_card_no.Trim
                            adoDataRowEmp("status") = mSeEmpData.emp_status
                            adoDataRowEmp("description") = mSeEmpData.emp_desc
                            adoDataRowEmp("password") = encode(mSeEmpData.emp_sn)
                            adoDataRowEmp("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowEmp("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowEmp("employee_num") = mEmpLogin.no
                            adoDataRowEmp("default_setting_no") = nmDefaultSettingNo
                            adoDsEmp.Tables("employee_t").Rows.Add(adoDataRowEmp)
                            adoDaEmp.Update(adoDsEmp.Tables("employee_t"))
                            adoDsEmp.Tables("employee_t").AcceptChanges()
                            '新增員工群組
                            Dim newEmp As New employee_t
                            Dim bTempFlag As Boolean
                            bTempFlag = GetEmployeeData(adoConnection, mSeEmpData.emp_sn, mSeEmpData.emp_name, newEmp)
                            sSql = "SELECT * FROM emp_group_t WHERE no = 0"
                            Dim adoDaEmpGrp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoDsEmpGrp As New DataSet
                            Dim adoDataRowEmpGrp As DataRow
                            Dim adoCbEmpGrp As New MySqlConnector.MySqlCommandBuilder(adoDaEmpGrp)
                            adoDaEmpGrp.Fill(adoDsEmpGrp, "emp_group_t")
                            adoDaEmpGrp.InsertCommand = adoCbEmpGrp.GetInsertCommand()
                            adoDataRowEmpGrp = adoDsEmpGrp.Tables("emp_group_t").NewRow
                            adoDataRowEmpGrp("department_no") = mDepChk.no
                            adoDataRowEmpGrp("dep_job_title_no") = mJobChk.no
                            adoDataRowEmpGrp("employee_no") = newEmp.no
                            adoDataRowEmpGrp("employee_num") = mEmpLogin.no '操作者
                            adoDataRowEmpGrp("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDsEmpGrp.Tables("emp_group_t").Rows.Add(adoDataRowEmpGrp)
                            adoDaEmpGrp.Update(adoDsEmpGrp.Tables("emp_group_t"))
                            adoDsEmpGrp.Tables("emp_group_t").AcceptChanges()
                            '新增員工備註資料
                            sSql = "SELECT * FROM desc_employee_t WHERE no = 0"
                            Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoDsDesc As New DataSet
                            Dim adoDataRowDesc As DataRow
                            Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                            adoDaDesc.Fill(adoDsDesc, "desc_employee_t")
                            adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                            adoDataRowDesc = adoDsDesc.Tables("desc_employee_t").NewRow
                            adoDataRowDesc("description") = mSeEmpData.emp_desc
                            adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowDesc("employee_num") = mEmpLogin.no '操作者
                            adoDataRowDesc("employee_no") = newEmp.no
                            adoDsDesc.Tables("desc_employee_t").Rows.Add(adoDataRowDesc)
                            adoDaDesc.Update(adoDsDesc.Tables("desc_employee_t"))
                            adoDsDesc.Tables("desc_employee_t").AcceptChanges()
                            '設定員工門禁卡
                            '取得部門職務門禁權限
                            sSql = "SELECT * FROM access_ctl_permission_t WHERE  dep_job_title_no = " & mJobChk.no & " ORDER BY access_ctl_list_no"
                            Dim adoAccess_Ctl As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoAccess_CtlDataSet As New DataSet
                            Dim nAccess_CtlCount As Int32
                            Dim mAccess_Ctl As New List(Of access_ctl_permissionModel)
                            adoAccess_Ctl.Fill(adoAccess_CtlDataSet, "access_ctl_permission_t")
                            nAccess_CtlCount = adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows.Count
                            For ni = 0 To nAccess_CtlCount - 1
                                If adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows(ni)("permission") = 1 Then
                                    '取得讀卡機IPADDRES
                                    Dim mAccessCtlList As New access_ctl_list_t
                                    If GetAccessCtlListData(adoConnection, adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows(ni)("access_ctl_list_no"), mAccessCtlList) Then
                                        If mAccessCtlList.type = 0 And mAccessCtlList.status = 1 Then
                                            '門禁卡號寫入讀卡機
                                            wsWeakControl.E05_SetAccessControlMachineCardContent(mAccessCtlList.ip_address, 1621, newEmp.no.ToString, Mid(mSeEmpData.access_card_no.Trim, 1, 5), Mid(mSeEmpData.access_card_no.Trim, 7, 5), "0", "0")
                                        ElseIf mAccessCtlList.type = 1 And mAccessCtlList.status = 1 Then
                                            '門禁卡號寫入考勤機
                                            wsWeakControl.E03_SetAttendanceMachineCardContent(mAccessCtlList.ip_address, 1621, newEmp.no.ToString, Mid(mSeEmpData.access_card_no.Trim, 1, 5), Mid(mSeEmpData.access_card_no.Trim, 7, 5), "0")
                                            '員工姓名寫入考勤機
                                            wsWeakControl.E13_SetName(mAccessCtlList.ip_address, 1621, newEmp.no.ToString, newEmp.name.Trim)
                                        End If
                                    End If
                                Else
                                    '取得讀卡機IPADDRES
                                    Dim mAccessCtlList As New access_ctl_list_t
                                    If GetAccessCtlListData(adoConnection, adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows(ni)("access_ctl_list_no"), mAccessCtlList) Then
                                        If mAccessCtlList.type = 0 And mAccessCtlList.status = 1 Then
                                            '門禁卡號寫入讀卡機
                                            wsWeakControl.E05_SetAccessControlMachineCardContent(mAccessCtlList.ip_address, 1621, newEmp.no.ToString, "00000", "00000", "0", "0")
                                        ElseIf mAccessCtlList.type = 1 And mAccessCtlList.status = 1 Then
                                            '門禁卡號寫入考勤機
                                            wsWeakControl.E03_SetAttendanceMachineCardContent(mAccessCtlList.ip_address, 1621, newEmp.no.ToString, Mid(mSeEmpData.access_card_no.Trim, 1, 5), Mid(mSeEmpData.access_card_no.Trim, 7, 5), "0")
                                            '員工姓名寫入考勤機
                                            wsWeakControl.E13_SetName(mAccessCtlList.ip_address, 1621, newEmp.no.ToString, newEmp.name.Trim)
                                        End If
                                    End If
                                End If

                            Next
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                        End If
                        If mSeEmpData.operatemode = "U" Then
                            Dim sAccCarNo As String = ""
                            If mSeEmpData.emp_status = 0 Then
                                sAccCarNo = "00000:00000"
                            Else
                                sAccCarNo = mSeEmpData.access_card_no.Trim
                            End If
                            '更新員工資料
                            adoDaEmp.UpdateCommand = adoCbEmp.GetUpdateCommand
                            adoDataRowEmp = adoDsEmp.Tables("employee_t").Rows(0)
                            adoDataRowEmp("name") = mSeEmpData.emp_name
                            adoDataRowEmp("access_card_no") = sAccCarNo
                            adoDataRowEmp("status") = mSeEmpData.emp_status
                            adoDataRowEmp("description") = mSeEmpData.emp_desc
                            adoDataRowEmp("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH: mm:ss")
                            adoDataRowEmp("employee_num") = mEmpLogin.no
                            adoDaEmp.Update(adoDsEmp.Tables("employee_t"))
                            adoDsEmp.Tables("employee_t").AcceptChanges()
                            '更新員工群組
                            Dim newEmp As New employee_t
                            Dim bTempFlag As Boolean
                            bTempFlag = GetEmployeeData(adoConnection, mSeEmpData.emp_sn, mSeEmpData.emp_name, newEmp)
                            sSql = "SELECT * FROM emp_group_t WHERE employee_no = " & newEmp.no
                            Dim adoDaEmpGrp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoDsEmpGrp As New DataSet
                            Dim adoDataRowEmpGrp As DataRow
                            Dim adoCbEmpGrp As New MySqlConnector.MySqlCommandBuilder(adoDaEmpGrp)
                            adoDaEmpGrp.Fill(adoDsEmpGrp, "emp_group_t")
                            If adoDsEmpGrp.Tables("emp_group_t").Rows.Count = 0 Then
                                mReturn.returnstatus = 0
                                If GetMessagecode(adoConnection, "B02007", mMessage) Then
                                    mReturn.returndescription = mMessage.messagename
                                Else
                                    mReturn.returndescription = "更新失敗：查無可更新員工部門/職務群組" 'M0016
                                End If
                                Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            Else
                                adoDaEmpGrp.UpdateCommand = adoCbEmpGrp.GetUpdateCommand
                                adoDataRowEmpGrp = adoDsEmpGrp.Tables("emp_group_t").Rows(0)
                                adoDataRowEmpGrp("department_no") = mDepChk.no
                                adoDataRowEmpGrp("dep_job_title_no") = mJobChk.no
                                adoDataRowEmpGrp("employee_no") = newEmp.no
                                adoDataRowEmpGrp("employee_num") = mEmpLogin.no
                                adoDaEmpGrp.Update(adoDsEmpGrp.Tables("emp_group_t"))
                                adoDsEmpGrp.Tables("emp_group_t").AcceptChanges()
                                '新增員工備註資料
                                sSql = "SELECT * FROM desc_employee_t WHERE no = 0"
                                Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoDsDesc As New DataSet
                                Dim adoDataRowDesc As DataRow
                                Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                                adoDaDesc.Fill(adoDsDesc, "desc_employee_t")
                                adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                                adoDataRowDesc = adoDsDesc.Tables("desc_employee_t").NewRow
                                adoDataRowDesc("description") = mSeEmpData.emp_desc
                                adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                                adoDataRowDesc("employee_num") = mEmpLogin.no
                                adoDataRowDesc("employee_no") = newEmp.no
                                adoDsDesc.Tables("desc_employee_t").Rows.Add(adoDataRowDesc)
                                adoDaDesc.Update(adoDsDesc.Tables("desc_employee_t"))
                                adoDsDesc.Tables("desc_employee_t").AcceptChanges()
                                '設定員工門禁卡
                                '取得部門職務門禁權限
                                sSql = "SELECT * FROM access_ctl_permission_t WHERE dep_job_title_no = " & mJobChk.no & " ORDER BY access_ctl_list_no"
                                Dim adoAccess_Ctl As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoAccess_CtlDataSet As New DataSet
                                Dim nAccess_CtlCount As Int32
                                Dim mAccess_Ctl As New List(Of access_ctl_permissionModel)
                                adoAccess_Ctl.Fill(adoAccess_CtlDataSet, "access_ctl_permission_t")
                                nAccess_CtlCount = adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows.Count
                                For ni = 0 To nAccess_CtlCount - 1
                                    If adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows(ni)("permission") = 1 Then
                                        '取得讀卡機IPADDRES
                                        Dim mAccessCtlList As New access_ctl_list_t
                                        If GetAccessCtlListData(adoConnection, adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows(ni)("access_ctl_list_no"), mAccessCtlList) Then
                                            If mAccessCtlList.type = 0 And mAccessCtlList.status = 1 Then
                                                '門禁卡號寫入讀卡機
                                                wsWeakControl.E05_SetAccessControlMachineCardContent(mAccessCtlList.ip_address, 1621, newEmp.no.ToString, Mid(sAccCarNo.Trim, 1, 5), Mid(sAccCarNo.Trim, 7, 5), "0", "0")
                                            ElseIf mAccessCtlList.type = 1 And mAccessCtlList.status = 1 Then
                                                '門禁卡號寫入考勤機
                                                wsWeakControl.E03_SetAttendanceMachineCardContent(mAccessCtlList.ip_address, 1621, newEmp.no.ToString, Mid(sAccCarNo.Trim, 1, 5), Mid(sAccCarNo, 7, 5), "0")
                                                '員工姓名寫入考勤機
                                                wsWeakControl.E13_SetName(mAccessCtlList.ip_address, 1621, newEmp.no.ToString, newEmp.name.Trim)
                                            End If
                                        End If
                                    Else
                                        '取得讀卡機IPADDRES
                                        Dim mAccessCtlList As New access_ctl_list_t
                                        If GetAccessCtlListData(adoConnection, adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows(ni)("access_ctl_list_no"), mAccessCtlList) Then
                                            If mAccessCtlList.type = 0 And mAccessCtlList.status = 1 Then
                                                '門禁卡號寫入讀卡機
                                                wsWeakControl.E05_SetAccessControlMachineCardContent(mAccessCtlList.ip_address, 1621, newEmp.no.ToString, "00000", "00000", "0", "0")
                                            ElseIf mAccessCtlList.type = 1 And mAccessCtlList.status = 1 Then
                                                '門禁卡號寫入考勤機
                                                wsWeakControl.E03_SetAttendanceMachineCardContent(mAccessCtlList.ip_address, 1621, newEmp.no.ToString, Mid(sAccCarNo.Trim, 1, 5), Mid(sAccCarNo, 7, 5), "0")
                                                '員工姓名寫入考勤機
                                                wsWeakControl.E13_SetName(mAccessCtlList.ip_address, 1621, newEmp.no.ToString, newEmp.name.Trim)
                                            End If
                                        End If
                                    End If
                                Next
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                            End If
                        End If
                        If mSeEmpData.operatemode = "C" Then
                            mReturn.returnstatus = 1
                            If GetMessagecode(adoConnection, "MESG003", mMessage) Then
                                mReturn.returndescription = mMessage.messagename
                            Else
                                mReturn.returndescription = "資料新增完成"
                            End If
                            Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        Else
                            mReturn.returnstatus = 1
                            If GetMessagecode(adoConnection, "MESG004", mMessage) Then
                                mReturn.returndescription = mMessage.messagename
                            Else
                                mReturn.returndescription = "資料更新完成"
                            End If
                            Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        If GetMessagecode(adoConnection, "MESG001", mMessage) Then
                            mReturn.returndescription = mMessage.messagename
                        Else
                            mReturn.returndescription = "資料庫開啟失敗"
                        End If

                        Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If

                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[B_02_SetEmployee]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            mReturn.returndescription = "編輯員工資料異常,請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="設定初始密碼")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function B_03_SetEmpDefPwd(sEmp_sn As String, sEmp_num As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[B_03_SetEmpDefPwd]" & "step1." & "[Input] :" & "sEmp_sn:" & sEmp_sn & ";" & "sEmp_num:" & sEmp_num)
            '判斷欄位合理性
            If String.IsNullOrEmpty(sEmp_sn) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "員工工號錯誤，請輸入員工工號" 'M1005
                Call WriteLogFile(smLogFilePath, "[B_03_SetEmpDefPwd]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            If String.IsNullOrEmpty(sEmp_num) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "查無操作員工工號" 'M0014
                Call WriteLogFile(smLogFilePath, "[B_03_SetEmpDefPwd]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            '取得編輯資料
            Dim mSetEmpDefPwd As New SetEmpDefPwd
            mSetEmpDefPwd.emp_sn = sEmp_sn
            mSetEmpDefPwd.emp_num = sEmp_num
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '判斷員工編號
                Dim mEmp As New employee_t
                If GetEmployeeData(adoConnection, mSetEmpDefPwd.emp_sn, "", mEmp) Then
                    '設定密碼初始值
                    Dim sSql As String
                    sSql = "SELECT * FROM employee_t WHERE no =" & mEmp.no
                    Dim adoDaEmp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsEmp As New DataSet
                    Dim adoDataRowEmp As DataRow
                    Dim adoCbEmp As New MySqlConnector.MySqlCommandBuilder(adoDaEmp)
                    adoDaEmp.Fill(adoDsEmp, "employee_t")
                    adoDaEmp.UpdateCommand = adoCbEmp.GetUpdateCommand
                    adoDataRowEmp = adoDsEmp.Tables("employee_t").Rows(0)
                    adoDataRowEmp("password") = encode(mEmp.employee_sn)
                    adoDataRowEmp("description") = "恢復密碼初始值"
                    adoDataRowEmp("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDaEmp.Update(adoDsEmp.Tables("employee_t"))
                    adoDsEmp.Tables("employee_t").AcceptChanges()
                    '新增員工備註資料
                    Dim newEmp As New employee_t
                    Dim bTempFlag As Boolean
                    bTempFlag = GetEmployeeData(adoConnection, mSetEmpDefPwd.emp_num, "", newEmp)
                    sSql = "SELECT * FROM desc_employee_t WHERE no = 0"
                    Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsDesc As New DataSet
                    Dim adoDataRowDesc As DataRow
                    Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                    adoDaDesc.Fill(adoDsDesc, "desc_employee_t")
                    adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                    adoDataRowDesc = adoDsDesc.Tables("desc_employee_t").NewRow
                    adoDataRowDesc("description") = "恢復密碼初始值"
                    adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowDesc("employee_num") = newEmp.no
                    adoDataRowDesc("employee_no") = mEmp.no
                    adoDsDesc.Tables("desc_employee_t").Rows.Add(adoDataRowDesc)
                    adoDaDesc.Update(adoDsDesc.Tables("desc_employee_t"))
                    adoDsDesc.Tables("desc_employee_t").AcceptChanges()
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 1
                    If GetMessagecode(adoConnection, "B03001", mMessage) Then
                        mReturn.returndescription = mMessage.messagename
                    Else
                        mReturn.returndescription = "已恢復密碼初始值"
                    End If

                    Call WriteLogFile(smLogFilePath, "[B_03_SetEmpDefPwd]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    If GetMessagecode(adoConnection, "B03002", mMessage) Then
                        mReturn.returndescription = mMessage.messagename
                    Else
                        mReturn.returndescription = "查無員工資料"
                    End If
                    Call WriteLogFile(smLogFilePath, "[B_03_SetEmpDefPwd]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 0
                If GetMessagecode(adoConnection, "MESG001", mMessage) Then
                    mReturn.returndescription = mMessage.messagename
                Else
                    mReturn.returndescription = "資料庫開啟失敗"
                End If
                Call WriteLogFile(smLogFilePath, "[B_03_SetEmpDefPwd]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[B_03_SetEmpDefPwd]" & "[Exception] :" & "sEmp_sn:" & sEmp_sn & ";" & "sEmp_num:" & sEmp_num & ";" & ex.Message)
            mReturn.returnstatus = 0
            mReturn.returndescription = "設定初始密碼異常,請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得部門下拉式選單資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function B_04_GetDepList(querymod As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mDepList As New GetDepListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[B_04_GetDepList]" & "step1." & "[Input] :" & "querymod:" & querymod)

            If String.IsNullOrEmpty(querymod) Then
                mDepList.returnstatus = 0
                mDepList.returndescription = "查詢條件錯誤，請輸入查詢條件" 'M1014
                Call WriteLogFile(smLogFilePath, "[B_04_GetDepList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepList))
                Return JsonConvert.SerializeObject(mDepList)
            End If
            If querymod <> "ALL" Then
                mDepList.returnstatus = 0
                mDepList.returndescription = "查詢條件錯誤，請輸入查詢條件" 'M1014
                Call WriteLogFile(smLogFilePath, "[B_04_GetDepList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepList))
                Return JsonConvert.SerializeObject(mDepList)
            Else
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    sSql = "SELECT * FROM department_t"
                    Dim adoDep As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDepDataSet As New DataSet
                    Dim nDepCount As Int32
                    adoDep.Fill(adoDepDataSet, "department_t")
                    nDepCount = adoDepDataSet.Tables("department_t").Rows.Count
                    Dim mDeplst As New List(Of DepNameListModel)
                    For ni = 0 To nDepCount - 1
                        mDeplst.Add(New DepNameListModel() With {
                                       .no = adoDepDataSet.Tables("department_t").Rows(ni)("no"),
                                       .name = adoDepDataSet.Tables("department_t").Rows(ni)("department_name")
                                       })
                    Next
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mDepList.returnstatus = 1
                    If GetMessagecode(adoConnection, "MESG002", mMessage) Then
                        mDepList.returndescription = mMessage.messagename
                    Else
                        mDepList.returndescription = "成功"
                    End If
                    mDepList.deplist = mDeplst
                    Call WriteLogFile(smLogFilePath, "[B_04_GetDepList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepList))
                    Return JsonConvert.SerializeObject(mDepList)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mDepList.returnstatus = 0
                    If GetMessagecode(adoConnection, "MESG001", mMessage) Then
                        mDepList.returndescription = mMessage.messagename
                    Else
                        mDepList.returndescription = "開啟資料庫失敗"
                    End If
                    Call WriteLogFile(smLogFilePath, "[B_04_GetDepList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepList))
                    Return JsonConvert.SerializeObject(mDepList)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[B_04_GetDepList]" & "[Exception] :" & "querymod:" & querymod & ";" & ex.Message)
            mDepList.returnstatus = 0
            mDepList.returndescription = "取得部門下拉式選單資料異常,請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mDepList)
        End Try

    End Function
    <WebMethod(Description:="取得職務下拉式選單資料(可與部門連動)")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function B_05_GetJobList(dep_name As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mJobList As New GetJobListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[B_05_GetJobList]" & "step1." & "[Input] :" & "dep_name:" & dep_name)
            If String.IsNullOrEmpty(dep_name) Then
                mJobList.returnstatus = 0
                mJobList.returndescription = "查詢條件錯誤，請輸入查詢條件" 'M1014
                Return JsonConvert.SerializeObject(mJobList)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                If dep_name = "ALL" Then
                    sSql = "SELECT * FROM dep_job_title_t"
                Else
                    Dim mDep As New department_t
                    If GetDepartment(adoConnection, dep_name, mDep) Then
                        sSql = "SELECT * FROM dep_job_title_t WHERE department_no =" & mDep.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mJobList.returnstatus = 0
                        If GetMessagecode(adoConnection, "B05001", mMessage) Then
                            mJobList.returndescription = mMessage.messagename
                        Else
                            mJobList.returndescription = "查無部門名稱"
                        End If
                        Call WriteLogFile(smLogFilePath, "[B_05_GetJobList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mJobList))
                        Return JsonConvert.SerializeObject(mJobList)
                    End If
                End If
                Dim adoJob As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoJobDataSet As New DataSet
                Dim nJobCount As Int32
                adoJob.Fill(adoJobDataSet, "dep_job_title_t")
                nJobCount = adoJobDataSet.Tables("dep_job_title_t").Rows.Count
                Dim mJoblst As New List(Of JobNameListModel)
                For ni = 0 To nJobCount - 1
                    mJoblst.Add(New JobNameListModel() With {
                                   .no = adoJobDataSet.Tables("dep_job_title_t").Rows(ni)("no"),
                                   .name = adoJobDataSet.Tables("dep_job_title_t").Rows(ni)("job_name")
                                   })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mJobList.returnstatus = 1
                If GetMessagecode(adoConnection, "MESG002", mMessage) Then
                    mJobList.returndescription = mMessage.messagename
                Else
                    mJobList.returndescription = "成功"
                End If
                mJobList.joblist = mJoblst
                Call WriteLogFile(smLogFilePath, "[B_05_GetJobList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mJobList))
                Return JsonConvert.SerializeObject(mJobList)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mJobList.returnstatus = 0
                If GetMessagecode(adoConnection, "MESG001", mMessage) Then
                    mJobList.returndescription = mMessage.messagename
                Else
                    mJobList.returndescription = "開啟資料庫失敗" 'M0002
                End If
                Call WriteLogFile(smLogFilePath, "[B_05_GetJobList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mJobList))
                Return JsonConvert.SerializeObject(mJobList)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[B_05_GetJobList]" & "[Exception] :" & "dep_name:" & dep_name & ";" & ex.Message)
            mJobList.returnstatus = 0
            mJobList.returndescription = "取得職務下拉式選單資料異常,請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mJobList)
        End Try
    End Function
    <WebMethod(Description:="取得部門及職務的資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function B_07_GetDepJob(dep_name As String, job_name As String) As String '權限管理(部門及職務管理)-取得部門及職務的資料
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mDepJob As New GetDepJobModel
        Dim sSqlDepWhere As String = "" 'SQL 語法
        Dim sSqlJobWhere As String = "" 'SQL 語法
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[B_07_GetDepJob]" & "step1." & "[Input] :" & "dep_name:" & dep_name & ";" & "job_name:" & job_name)
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '組合查詢條件
                If dep_name.Trim = "ALL" Or String.IsNullOrEmpty(dep_name.Trim) Then
                    sSqlDepWhere = sSqlDepWhere & ""
                Else
                    '判斷查詢部門名稱是否存在
                    Dim mDep As New department_t
                    If GetDepartment(adoConnection, dep_name, mDep) Then
                        sSqlDepWhere = sSqlDepWhere & " AND department_no=" & mDep.no
                    Else
                        sSqlDepWhere = sSqlDepWhere & ""
                    End If
                End If

                If job_name.Trim = "ALL" Or String.IsNullOrEmpty(job_name.Trim) Then
                    sSqlJobWhere = sSqlJobWhere & ""
                Else
                    sSqlJobWhere = sSqlJobWhere & " AND job_name = '" & job_name.Trim & "'"
                End If

                If job_name.Trim = "ALL" Or String.IsNullOrEmpty(job_name.Trim) Then
                    sSqlJobWhere = sSqlJobWhere & ""
                Else
                    sSqlJobWhere = sSqlJobWhere & " AND job_name = '" & job_name.Trim & "'"
                End If
                '取得職務資料
                sSql = "SELECT * FROM dep_job_title_t WHERE 0=0 " & sSqlDepWhere & sSqlJobWhere
                sSql = sSql & " ORDER BY no "
                Dim adoJob As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoJobDataSet As New DataSet
                Dim nJobCount As Int32
                adoJob.Fill(adoJobDataSet, "dep_job_title_t")
                nJobCount = adoJobDataSet.Tables("dep_job_title_t").Rows.Count
                Dim mJob As New List(Of depjoblistModel)
                If nJobCount = 0 Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mDepJob.returnstatus = 0
                    If GetMessagecode(adoConnection, "B07001", mMessage) Then
                        mDepJob.returndescription = mMessage.messagename
                    Else
                        mDepJob.returndescription = "查無職務資料"
                    End If
                    Call WriteLogFile(smLogFilePath, "[B_07_GetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJob))
                    Return JsonConvert.SerializeObject(mDepJob)
                Else
                    For ni = 0 To nJobCount - 1
                        '取得部門名稱
                        Dim mDepNew As New department_t
                        Dim sDepName As String = ""
                        If GetDepartment(adoConnection, adoJobDataSet.Tables("dep_job_title_t").Rows(ni)("department_no"), mDepNew) Then
                            sDepName = mDepNew.department_name
                        Else
                            sDepName = ""
                        End If
                        '寫入回傳資料
                        mJob.Add(New depjoblistModel() With {
                          .dep_name = sDepName,
                          .job_name = adoJobDataSet.Tables("dep_job_title_t").Rows(ni)("job_name"),
                          .job_status = adoJobDataSet.Tables("dep_job_title_t").Rows(ni)("job_status"),
                          .access_status = adoJobDataSet.Tables("dep_job_title_t").Rows(ni)("access_status"),
                          .function_status = adoJobDataSet.Tables("dep_job_title_t").Rows(ni)("function_status")
                          })
                    Next
                End If
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mDepJob.returnstatus = 1
                If GetMessagecode(adoConnection, "MESG002", mMessage) Then
                    mDepJob.returndescription = mMessage.messagename
                Else
                    mDepJob.returndescription = "成功"
                End If
                mDepJob.depjoblist = mJob
                Call WriteLogFile(smLogFilePath, "[B_07_GetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJob))
                Return JsonConvert.SerializeObject(mDepJob)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mDepJob.returnstatus = 0
                If GetMessagecode(adoConnection, "MESG001", mMessage) Then
                    mDepJob.returndescription = mMessage.messagename
                Else
                    mDepJob.returndescription = "開啟資料庫失敗"
                End If

                Call WriteLogFile(smLogFilePath, "[B_07_GetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJob))
                Return JsonConvert.SerializeObject(mDepJob)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[B_07_GetDepJob]" & "[Exception] :" & "dep_name:" & dep_name & ";" & "job_name:" & job_name & ";" & ex.Message)
            mDepJob.returnstatus = 0
            mDepJob.returndescription = "取得部門及職務的資料異常,請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mDepJob)
        End Try
    End Function
    <WebMethod(Description:="編輯部門資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function B_08_SetDep(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[B_08_SetDep]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料" 'M1015
                Call WriteLogFile(smLogFilePath, "[B_08_SetDep]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                '判斷編輯動作
                If objJoson("operatemode").ToString <> "C" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式" 'M1017
                    Call WriteLogFile(smLogFilePath, "[B_08_SetDep]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    '判斷欄位合理性
                    If String.IsNullOrEmpty(objJoson("emp_num")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "員工工號錯誤，請輸入員工工號" 'M1005
                        Call WriteLogFile(smLogFilePath, "[B_08_SetDep]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("dep_name")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "部門名稱錯誤，請輸入正確的部門名稱" 'M1006
                        Call WriteLogFile(smLogFilePath, "[B_08_SetDep]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    '取得編輯資料
                    Dim mSetDepData As New SetDepModel
                    mSetDepData.operatemode = objJoson("operatemode")
                    mSetDepData.dep_name = objJoson("dep_name")
                    mSetDepData.emp_num = objJoson("emp_num")
                    adoConnection.ConnectionString = DbConString(smDbIP)
                    adoConnection.Open()
                    If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                        Dim mEmp As New employee_t
                        Dim nEmpNo As Int32 = 0
                        If GetEmployeeData(adoConnection, mSetDepData.emp_num, "", mEmp) Then
                            nEmpNo = mEmp.no
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            If GetMessagecode(adoConnection, "B08001", mMessage) Then
                                mReturn.returndescription = mMessage.messagename
                            Else
                                mReturn.returndescription = "查無操作員工工號"
                            End If

                            Call WriteLogFile(smLogFilePath, "[B_08_SetDep]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                        Dim sSql As String
                        '新增部門資料
                        sSql = "SELECT * FROM department_t WHERE no =0"
                        Dim adoDaDep As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsDep As New DataSet
                        Dim adoDataRowDep As DataRow
                        Dim adoCbDep As New MySqlConnector.MySqlCommandBuilder(adoDaDep)
                        adoDaDep.Fill(adoDsDep, "department_t")
                        '新增部門資料
                        adoDaDep.InsertCommand = adoCbDep.GetInsertCommand()
                        adoDataRowDep = adoDsDep.Tables("department_t").NewRow
                        adoDataRowDep("department_name") = mSetDepData.dep_name
                        adoDataRowDep("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowDep("modfy_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowDep("employee_no") = nEmpNo
                        adoDataRowDep("employee_num") = nEmpNo
                        adoDsDep.Tables("department_t").Rows.Add(adoDataRowDep)
                        adoDaDep.Update(adoDsDep.Tables("department_t"))
                        adoDsDep.Tables("department_t").AcceptChanges()
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 1
                        If GetMessagecode(adoConnection, "MESG004", mMessage) Then
                            mReturn.returndescription = mMessage.messagename
                        Else
                            mReturn.returndescription = "資料更新完成"
                        End If
                        Call WriteLogFile(smLogFilePath, "[B_08_SetDep]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        If GetMessagecode(adoConnection, "MESG001", mMessage) Then
                            mReturn.returndescription = mMessage.messagename
                        Else
                            mReturn.returndescription = "資料庫開啟失敗"
                        End If
                        Call WriteLogFile(smLogFilePath, "[B_08_SetDep]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If

                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[B_08_SetDep]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            mReturn.returndescription = "編輯部門資料異常,請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try

    End Function
    <WebMethod(Description:="編輯部門及職務的資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function B_09_SetDepJob(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料" 'M1015
                Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                '判斷編輯動作
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式" 'M1017
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    '判斷欄位合理性
                    If String.IsNullOrEmpty(objJoson("dep_name")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "部門名稱錯誤，請輸入正確的部門名稱" 'M1006
                        Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("job_name")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "職務名稱錯誤，請輸入職務名稱" 'M1007
                        Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("job_status")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "職務狀態錯誤，請輸入職務狀態" 'M1019
                        Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("emp_num")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無操作員工工號" 'M0014
                        Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    '取得編輯資料
                    Dim mSetDepJobData As New SetDepJobModel
                    mSetDepJobData.operatemode = objJoson("operatemode")
                    adoConnection.ConnectionString = DbConString(smDbIP)
                    adoConnection.Open()
                    If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                        '確認登入員工工號
                        mSetDepJobData.emp_num = objJoson("emp_num")
                        Dim mEmp As New employee_t
                        Dim nEmpNo As Int32 = 0
                        If GetEmployeeData(adoConnection, mSetDepJobData.emp_num, "", mEmp) Then
                            nEmpNo = mEmp.no
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            If GetMessagecode(adoConnection, "B09001", mMessage) Then
                                mReturn.returndescription = mMessage.messagename
                            Else
                                mReturn.returndescription = "查無操作員工工號"
                            End If
                            Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                        mSetDepJobData.dep_name = objJoson("dep_name")
                        mSetDepJobData.job_name = objJoson("job_name")
                        mSetDepJobData.job_status = objJoson("job_status")
                        If mSetDepJobData.operatemode = "C" Then
                            mSetDepJobData.access_status = 2
                            mSetDepJobData.function_status = 2
                        End If
                        If mSetDepJobData.operatemode = "U" Then
                            mSetDepJobData.access_status = objJoson("access_status")
                            mSetDepJobData.function_status = objJoson("function_status")
                            If mSetDepJobData.access_status < 0 And mSetDepJobData.access_status > 2 Then
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                If GetMessagecode(adoConnection, "B09002", mMessage) Then
                                    mReturn.returndescription = mMessage.messagename
                                Else
                                    mReturn.returndescription = "門禁管理狀態錯誤，請輸入正確的門禁管理狀態"
                                End If

                                Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                            If mSetDepJobData.function_status < 0 And mSetDepJobData.function_status > 2 Then
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                If GetMessagecode(adoConnection, "B09003", mMessage) Then
                                    mReturn.returndescription = mMessage.messagename
                                Else
                                    mReturn.returndescription = "平台權限狀態錯誤，請輸入正確的平台權限狀態"
                                End If
                                Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                        End If
                        mSetDepJobData.job_des = objJoson("job_des")
                        If mSetDepJobData.job_status >= 0 And mSetDepJobData.job_status <= 1 Then
                            Dim sSql As String
                            '判斷部門資料
                            Dim mDep As New department_t
                            Dim nDepartmentNo As Int32 = 0
                            If GetDepartment(adoConnection, mSetDepJobData.dep_name.Trim, mDep) Then
                                nDepartmentNo = mDep.no
                            Else
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                If GetMessagecode(adoConnection, "B09004", mMessage) Then
                                    mReturn.returndescription = mMessage.messagename
                                Else
                                    mReturn.returndescription = "編輯失敗：查無編輯部門資料"
                                End If

                                Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                            '判斷職務資料
                            Dim mJob As New dep_job_title_t
                            Dim bFlagJob As Boolean = GetDepJobTitle(adoConnection, mSetDepJobData.job_name.Trim, mJob)
                            If mSetDepJobData.operatemode = "C" And bFlagJob = True Then
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                If GetMessagecode(adoConnection, "B09005", mMessage) Then
                                    mReturn.returndescription = mMessage.messagename
                                Else
                                    mReturn.returndescription = "新增失敗：輸入職務名稱已存在" 'M0018
                                End If
                                Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                            Dim nJobno As Int32 = 0
                            If mSetDepJobData.operatemode = "U" And bFlagJob = False Then
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                If GetMessagecode(adoConnection, "B09006", mMessage) Then
                                    mReturn.returndescription = mMessage.messagename
                                Else
                                    mReturn.returndescription = "編輯失敗：輸入職務名稱不存在"
                                End If

                                Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            Else
                                nJobno = mJob.no
                            End If
                            '取得職務資料
                            If mSetDepJobData.operatemode = "C" Then
                                sSql = "SELECT * FROM dep_job_title_t WHERE no = 0"
                            Else
                                sSql = "SELECT * FROM dep_job_title_t WHERE department_no =" & nDepartmentNo & " AND no=" & nJobno
                            End If
                            Dim adoDaJob As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoDsJob As New DataSet
                            Dim adoDataRowJob As DataRow
                            Dim adoCbJob As New MySqlConnector.MySqlCommandBuilder(adoDaJob)
                            adoDaJob.Fill(adoDsJob, "dep_job_title_t")
                            If mSetDepJobData.operatemode = "C" Then
                                '新增職務資料
                                adoDaJob.InsertCommand = adoCbJob.GetInsertCommand()
                                adoDataRowJob = adoDsJob.Tables("dep_job_title_t").NewRow
                                adoDataRowJob("department_no") = nDepartmentNo
                                adoDataRowJob("job_name") = mSetDepJobData.job_name
                                adoDataRowJob("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                                adoDataRowJob("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                                adoDataRowJob("job_status") = mSetDepJobData.job_status
                                adoDataRowJob("access_status") = 2 '未設定
                                adoDataRowJob("function_status") = 2 '未設定
                                adoDsJob.Tables("dep_job_title_t").Rows.Add(adoDataRowJob)
                                adoDaJob.Update(adoDsJob.Tables("dep_job_title_t"))
                                adoDsJob.Tables("dep_job_title_t").AcceptChanges()
                                '新增權限預設值
                                Dim mNewJob As New dep_job_title_t
                                Dim bFlag As Boolean = GetDepJobTitle(adoConnection, nDepartmentNo, mSetDepJobData.job_name, mNewJob)
                                '取得fn_group_t預設值
                                sSql = "SELECT * FROM fn_group_t WHERE dep_job_title_no = 1 ORDER BY sort"
                                Dim adoFn_group As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoFn_groupDataSet As New DataSet
                                Dim nFn_groupCount As Int32
                                adoFn_group.Fill(adoFn_groupDataSet, "Fn_group")
                                nFn_groupCount = adoFn_groupDataSet.Tables("Fn_group").Rows.Count
                                For ni = 0 To nFn_groupCount - 1
                                    '新增fn_group_t 預設值
                                    sSql = "SELECT * FROM fn_group_sub_t WHERE no = 0"
                                    Dim adoDaFn As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                    Dim adoDsFn As New DataSet
                                    Dim adoDataRowFn As DataRow
                                    Dim adoCbFn As New MySqlConnector.MySqlCommandBuilder(adoDaFn)
                                    adoDaFn.Fill(adoDsFn, "fn_group_t")
                                    adoDaFn.InsertCommand = adoCbFn.GetInsertCommand()
                                    adoDataRowFn = adoDsFn.Tables("fn_group_t").NewRow
                                    adoDataRowFn("dep_job_title_no") = mNewJob.no
                                    adoDataRowFn("permission") = 0
                                    adoDataRowFn("fn_group_no") = adoFn_groupDataSet.Tables("Fn_group").Rows(ni)("no")
                                    adoDsFn.Tables("fn_group_t").Rows.Add(adoDataRowFn)
                                    adoDaFn.Update(adoDsFn.Tables("fn_group_t"))
                                    adoDsFn.Tables("fn_group_t").AcceptChanges()
                                    '取得fn_page_t預設值
                                    Dim mNewFnGroup As New fn_group_t
                                    bFlag = GetFnGroup(adoConnection, mNewJob.no, adoFn_groupDataSet.Tables("Fn_group").Rows(ni)("group_name"), mNewFnGroup)
                                    sSql = "SELECT * FROM fn_page_t WHERE fn_group_no = " & adoFn_groupDataSet.Tables("Fn_group").Rows(ni)("no") & "  ORDER BY sort"
                                    Dim adoFn_page As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                    Dim adoFn_pageDataSet As New DataSet
                                    Dim nFn_pageCount As Int32
                                    adoFn_page.Fill(adoFn_pageDataSet, "Fn_page")
                                    nFn_pageCount = adoFn_pageDataSet.Tables("Fn_page").Rows.Count
                                    For nj = 0 To nFn_pageCount - 1
                                        '新增fn_page_t 預設值
                                        sSql = "SELECT * FROM fn_page_sub_t WHERE no = 0"
                                        Dim adoDaPage As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                        Dim adoDsPage As New DataSet
                                        Dim adoDataRowPage As DataRow
                                        Dim adoCbPage As New MySqlConnector.MySqlCommandBuilder(adoDaPage)
                                        adoDaPage.Fill(adoDsPage, "fn_page_t")
                                        adoDaPage.InsertCommand = adoCbPage.GetInsertCommand()
                                        adoDataRowPage = adoDsPage.Tables("fn_page_t").NewRow
                                        adoDataRowPage("permission") = 0
                                        adoDataRowPage("fn_page_no") = adoFn_pageDataSet.Tables("Fn_page").Rows(nj)("no")
                                        adoDataRowPage("fn_group_no") = adoFn_pageDataSet.Tables("Fn_page").Rows(nj)("fn_group_no")
                                        adoDataRowPage("dep_job_title_no") = mNewJob.no
                                        adoDsPage.Tables("fn_page_t").Rows.Add(adoDataRowPage)
                                        adoDaPage.Update(adoDsPage.Tables("fn_page_t"))
                                        adoDsPage.Tables("fn_page_t").AcceptChanges()
                                        '取得fn_list_t預設值
                                        Dim mNewFnPage As New fn_page_t
                                        bFlag = GetFnPage(adoConnection, mNewFnGroup.no, adoFn_pageDataSet.Tables("Fn_page").Rows(nj)("fn_page_name"), mNewFnPage)
                                        sSql = "SELECT * FROM fn_list_t WHERE function_page_no = " & adoFn_pageDataSet.Tables("Fn_page").Rows(nj)("no") & " ORDER BY sort"
                                        Dim adoFn_list As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                        Dim adoFn_listDataSet As New DataSet
                                        Dim nFn_listCount As Int32
                                        adoFn_list.Fill(adoFn_listDataSet, "Fn_list")
                                        nFn_listCount = adoFn_listDataSet.Tables("Fn_list").Rows.Count
                                        For nk = 0 To nFn_listCount - 1
                                            '新增fn_list_t預設值
                                            sSql = "SELECT * FROM fn_list_sub_t WHERE no = 0"
                                            Dim adoDaList As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                            Dim adoDsList As New DataSet
                                            Dim adoDataRowList As DataRow
                                            Dim adoCbList As New MySqlConnector.MySqlCommandBuilder(adoDaList)
                                            adoDaList.Fill(adoDsList, "fn_list_t")
                                            adoDaList.InsertCommand = adoCbList.GetInsertCommand()
                                            adoDataRowList = adoDsList.Tables("fn_list_t").NewRow
                                            adoDataRowList("permission") = 0
                                            adoDataRowList("fn_list_no") = adoFn_listDataSet.Tables("Fn_list").Rows(nk)("no")
                                            adoDataRowList("function_page_no") = adoFn_listDataSet.Tables("Fn_list").Rows(nk)("function_page_no")
                                            adoDataRowList("dep_job_title_no") = mNewJob.no
                                            adoDataRowList("fn_group_no") = adoFn_listDataSet.Tables("Fn_list").Rows(nk)("fn_group_no")
                                            adoDsList.Tables("fn_list_t").Rows.Add(adoDataRowList)
                                            adoDaList.Update(adoDsList.Tables("fn_list_t"))
                                            adoDsList.Tables("fn_list_t").AcceptChanges()
                                        Next
                                    Next
                                Next
                                '新增門禁預設值
                                '取得access_ctl_permission_t預設值
                                sSql = "SELECT * FROM access_ctl_permission_t WHERE dep_job_title_no = 1 ORDER BY access_ctl_list_no"
                                Dim adoAcc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoAccDataSet As New DataSet
                                Dim nAccCount As Int32
                                adoAcc.Fill(adoAccDataSet, "access_ctl_permission_t")
                                nAccCount = adoAccDataSet.Tables("access_ctl_permission_t").Rows.Count
                                For ni = 0 To nAccCount - 1
                                    '新增access_ctl_permission_t 預設值
                                    sSql = "SELECT * FROM access_ctl_permission_t WHERE no = 0"
                                    Dim adoDaAccCtl As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                    Dim adoDsAccCtl As New DataSet
                                    Dim adoDataRowAccCtl As DataRow
                                    Dim adoCbAccCtl As New MySqlConnector.MySqlCommandBuilder(adoDaAccCtl)
                                    adoDaAccCtl.Fill(adoDsAccCtl, "access_ctl_permission_t")
                                    adoDaAccCtl.InsertCommand = adoCbAccCtl.GetInsertCommand()
                                    adoDataRowAccCtl = adoDsAccCtl.Tables("access_ctl_permission_t").NewRow
                                    adoDataRowAccCtl("access_ctl_list_no") = adoAccDataSet.Tables("access_ctl_permission_t").Rows(ni)("access_ctl_list_no")
                                    adoDataRowAccCtl("dep_job_title_no") = mNewJob.no
                                    adoDataRowAccCtl("permission") = 0
                                    adoDsAccCtl.Tables("access_ctl_permission_t").Rows.Add(adoDataRowAccCtl)
                                    adoDaAccCtl.Update(adoDsAccCtl.Tables("access_ctl_permission_t"))
                                    adoDsAccCtl.Tables("access_ctl_permission_t").AcceptChanges()
                                Next
                            ElseIf mSetDepJobData.operatemode = "U" Then
                                '更新職務資料
                                adoDaJob.UpdateCommand = adoCbJob.GetUpdateCommand
                                adoDataRowJob = adoDsJob.Tables("dep_job_title_t").Rows(0)
                                adoDataRowJob("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                                adoDataRowJob("job_status") = mSetDepJobData.job_status
                                If mSetDepJobData.job_status = 0 Then
                                    adoDataRowJob("access_status") = 0 '部門無效門禁無效
                                    adoDataRowJob("function_status") = 0  '部門無效權限無效
                                Else
                                    adoDataRowJob("access_status") = 2 '門禁未設定
                                    adoDataRowJob("function_status") = 2  '權限未設定
                                    'sam 0215 修正
                                    'adoDataRowJob("access_status") = mSetDepJobData.access_status
                                    'adoDataRowJob("function_status") = mSetDepJobData.function_status
                                End If
                                adoDaJob.Update(adoDsJob.Tables("dep_job_title_t"))
                                adoDsJob.Tables("dep_job_title_t").AcceptChanges()
                            End If
                            '寫入部門職務備註
                            sSql = "SELECT * FROM desc_job_t WHERE no = 0"
                            Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoDsDesc As New DataSet
                            Dim adoDataRowDesc As DataRow
                            Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                            adoDaDesc.Fill(adoDsDesc, "desc_job_t")
                            Dim mDepJob As New dep_job_title_t
                            If GetDepJobTitle(adoConnection, mSetDepJobData.job_name, mDepJob) Then
                                adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                                adoDataRowDesc = adoDsDesc.Tables("desc_job_t").NewRow
                                If mSetDepJobData.job_des.Trim = "" Then
                                    If mSetDepJobData.operatemode = "C" Then
                                        adoDataRowDesc("description") = "新增職務資料"
                                    Else
                                        adoDataRowDesc("description") = "更新職務資料"
                                    End If
                                Else
                                    adoDataRowDesc("description") = mSetDepJobData.job_des
                                End If
                                adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                                adoDataRowDesc("employee_num") = nEmpNo
                                adoDataRowDesc("dep_job_title_no") = mDepJob.no
                                adoDsDesc.Tables("desc_job_t").Rows.Add(adoDataRowDesc)
                                adoDaDesc.Update(adoDsDesc.Tables("desc_job_t"))
                                adoDsDesc.Tables("desc_job_t").AcceptChanges()
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 1
                                If GetMessagecode(adoConnection, "MESG004", mMessage) Then
                                    mReturn.returndescription = mMessage.messagename
                                Else
                                    mReturn.returndescription = "資料編輯完成"
                                End If

                                Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            Else
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                If GetMessagecode(adoConnection, "B09007", mMessage) Then
                                    mReturn.returndescription = mMessage.messagename
                                Else
                                    mReturn.returndescription = "新增失敗：無法新增備註"
                                End If

                                Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            If GetMessagecode(adoConnection, "B09008", mMessage) Then
                                mReturn.returndescription = mMessage.messagename
                            Else
                                mReturn.returndescription = "職務狀態錯誤，請輸入正確職務狀態" 'M1023
                            End If
                            Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        If GetMessagecode(adoConnection, "MESG001", mMessage) Then
                            mReturn.returndescription = mMessage.messagename
                        Else
                            mReturn.returndescription = "資料庫開啟失敗"
                        End If

                        Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[B_09_SetDepJob]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            mReturn.returndescription = "編輯部門及職務的資料異常,請聯絡維護工程師訊息"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得平台權限資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function B_10_GetDepJobFn(dep_name As String, job_name As String) As String
        '變數宣告
        Dim sSql As String = "" 'SQL 語法
        Dim sSqlWhere As String = "" 'SQL 語法
        Dim mDepJobFn As New GetDepJobFnModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[B_10_GetDepJobFn]" & "step1." & "[Input] :" & "dep_name:" & dep_name & ";" & "job_name:" & job_name)
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                Dim mDep As New department_t
                Dim mJob As New dep_job_title_t
                If String.IsNullOrEmpty(dep_name) Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mDepJobFn.returnstatus = 0
                    mDepJobFn.returndescription = "部門名稱錯誤，請輸入正確的部門名稱" 'M1006
                    Call WriteLogFile(smLogFilePath, "[B_10_GetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobFn))
                    Return JsonConvert.SerializeObject(mDepJobFn)
                Else
                    If GetDepartment(adoConnection, dep_name, mDep) Then
                        sSqlWhere = sSqlWhere & " AND department_no =" & mDep.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mDepJobFn.returnstatus = 0
                        mDepJobFn.returndescription = "查無部門名稱" 'M0012
                        Call WriteLogFile(smLogFilePath, "[B_10_GetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobFn))
                        Return JsonConvert.SerializeObject(mDepJobFn)
                    End If
                End If
                If String.IsNullOrEmpty(job_name) Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mDepJobFn.returnstatus = 0
                    mDepJobFn.returndescription = "職務名稱錯誤，請輸入職務名稱" 'M1007
                    Call WriteLogFile(smLogFilePath, "[B_10_GetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobFn))
                    Return JsonConvert.SerializeObject(mDepJobFn)
                Else
                    If GetDepJobTitle(adoConnection, job_name, mJob) Then
                        sSqlWhere = sSqlWhere & " AND no =" & mJob.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mDepJobFn.returnstatus = 0
                        mDepJobFn.returndescription = "查無職務名稱" 'M0013
                        Call WriteLogFile(smLogFilePath, "[B_10_GetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobFn))
                        Return JsonConvert.SerializeObject(mDepJobFn)
                    End If
                End If
                '取得部門職務資料
                sSql = "SELECT * FROM dep_job_title_t WHERE 0=0 " & sSqlWhere
                Dim adoJob As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoJobDataSet As New DataSet
                Dim nJobCount As Int32
                adoJob.Fill(adoJobDataSet, "Job")
                nJobCount = adoJobDataSet.Tables("Job").Rows.Count
                If nJobCount <= 0 Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mDepJobFn.returnstatus = 0
                    mDepJobFn.returndescription = "查無部門職務資料" 'M0024
                    Call WriteLogFile(smLogFilePath, "[B_10_GetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobFn))
                    Return JsonConvert.SerializeObject(mDepJobFn)
                Else
                    '取得平台權限 功能群組設定 level 1
                    sSql = "SELECT * FROM fn_group_sub_t WHERE dep_job_title_no = " & adoJobDataSet.Tables("Job").Rows(0)("no") & " ORDER BY no"
                    Dim adoFn_group As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoFn_grouppDataSet As New DataSet
                    Dim nFn_groupCount As Int32
                    Dim mFn_group As New List(Of fn_group_permissionModel)
                    adoFn_group.Fill(adoFn_grouppDataSet, "Fn_group")
                    nFn_groupCount = adoFn_grouppDataSet.Tables("Fn_group").Rows.Count
                    For ni = 0 To nFn_groupCount - 1
                        '功能群組設定 level 2
                        sSql = "SELECT * FROM fn_page_sub_t WHERE dep_job_title_no = " & adoJobDataSet.Tables("Job").Rows(0)("no") & " AND fn_group_no = " & adoFn_grouppDataSet.Tables("Fn_group").Rows(ni)("fn_group_no") & "  ORDER BY no"
                        Dim adoFn_page As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoFn_pageDataSet As New DataSet
                        Dim nFn_pageCount As Int32
                        Dim mFn_page As New List(Of fn_page_permissionModel)
                        adoFn_page.Fill(adoFn_pageDataSet, "Fn_page")
                        nFn_pageCount = adoFn_pageDataSet.Tables("Fn_page").Rows.Count
                        For nj = 0 To nFn_pageCount - 1
                            '功能群組設定 level 3
                            sSql = "SELECT * FROM fn_list_sub_t WHERE dep_job_title_no = " & adoJobDataSet.Tables("Job").Rows(0)("no") & " AND fn_group_no = " & adoFn_grouppDataSet.Tables("Fn_group").Rows(ni)("fn_group_no") & " AND function_page_no = " & adoFn_pageDataSet.Tables("Fn_page").Rows(nj)("fn_page_no") & " ORDER BY no"
                            Dim adoFn_list As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoFn_listDataSet As New DataSet
                            Dim nFn_listCount As Int32
                            Dim mFn_list As New List(Of fn_list_permissionModel)
                            adoFn_list.Fill(adoFn_listDataSet, "Fn_list")
                            nFn_listCount = adoFn_listDataSet.Tables("Fn_list").Rows.Count
                            For nk = 0 To nFn_listCount - 1
                                Dim mFnList As New fn_list_t
                                If GetFnList(adoConnection, adoFn_listDataSet.Tables("Fn_list").Rows(nk)("fn_list_no"), mFnList) Then
                                    mFn_list.Add(New fn_list_permissionModel() With {
                                                .fn_list_no = adoFn_listDataSet.Tables("Fn_list").Rows(nk)("fn_list_no"),
                                                .fn_list_name = mFnList.fn_list_name,
                                                .permission = adoFn_listDataSet.Tables("Fn_list").Rows(nk)("permission")
                                                })
                                End If
                            Next
                            '回傳平台權限 功能群組設定 level 2
                            Dim mFnPage As New fn_page_t
                            If GetFnPage(adoConnection, adoFn_pageDataSet.Tables("Fn_page").Rows(nj)("fn_page_no"), mFnPage) Then
                                mFn_page.Add(New fn_page_permissionModel() With {
                                        .fn_page_no = adoFn_pageDataSet.Tables("Fn_page").Rows(nj)("fn_page_no"),
                                        .fn_page_name = mFnPage.fn_page_name,
                                        .permission = adoFn_pageDataSet.Tables("Fn_page").Rows(nj)("permission"),
                                        .fn_list = mFn_list
                                        })
                            End If

                        Next
                        '回傳平台權限 功能群組設定 level 1
                        Dim mFnGrp As New fn_group_t
                        If GetFnGroup(adoConnection, adoFn_grouppDataSet.Tables("Fn_group").Rows(ni)("fn_group_no"), mFnGrp) Then
                            mFn_group.Add(New fn_group_permissionModel() With {
                                    .fn_group_no = adoFn_grouppDataSet.Tables("Fn_group").Rows(ni)("fn_group_no"),
                                    .fn_group_name = mFnGrp.group_name,
                                    .permission = adoFn_grouppDataSet.Tables("Fn_group").Rows(ni)("permission"),
                                    .fn_page = mFn_page
                                    })
                        End If
                    Next
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mDepJobFn.returnstatus = 1
                    mDepJobFn.returndescription = "成功"
                    mDepJobFn.dep_name = dep_name
                    mDepJobFn.job_name = job_name
                    mDepJobFn.function_status = adoJobDataSet.Tables("Job").Rows(0)("function_status")
                    mDepJobFn.fn_group = mFn_group
                    Call WriteLogFile(smLogFilePath, "[B_10_GetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobFn))
                    Return JsonConvert.SerializeObject(mDepJobFn)
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mDepJobFn.returnstatus = 0
                mDepJobFn.returndescription = "開啟資料庫失敗" 'M0002
                Call WriteLogFile(smLogFilePath, "[B_10_GetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobFn))
                Return JsonConvert.SerializeObject(mDepJobFn)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[B_10_GetDepJobFn]" & "[Exception] :" & "dep_name:" & dep_name & ";" & "job_name:" & job_name & ";" & ex.Message)
            mDepJobFn.returnstatus = 0
            'mDepJobFn.returndescription = "取得平台權限資料異常 :" & ex.Message
            mDepJobFn.returndescription = "取得平台權限資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mDepJobFn)
        End Try
    End Function
    <WebMethod(Description:="編輯平台權限的資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function B_11_SetDepJobFn(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料" 'M1015
                Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                '判斷編輯動作
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式" 'M1017
                    Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    '判斷欄位合理性
                    If String.IsNullOrEmpty(objJoson("emp_num")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "員工工號錯誤，請輸入員工工號" 'M1005
                        Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("dep_name")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "部門名稱錯誤，請輸入正確的部門名稱" 'M1006
                        Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("job_name")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "職務名稱錯誤，請輸入職務名稱" 'M1007
                        Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("function_status")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "平台權限狀態錯誤，請輸入正確的平台權限狀態" 'M1024
                        Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If

                    '取得編輯資料
                    Dim mSetDepJobFnData As New SetDepJobFnModel
                    mSetDepJobFnData.operatemode = objJoson("operatemode")
                    mSetDepJobFnData.emp_num = objJoson("emp_num")
                    mSetDepJobFnData.dep_name = objJoson("dep_name")
                    mSetDepJobFnData.job_name = objJoson("job_name")
                    mSetDepJobFnData.function_status = objJoson("function_status")
                    mSetDepJobFnData.function_desc = objJoson("function_desc")
                    If objJoson("fn_group") IsNot Nothing Then
                        mSetDepJobFnData.fn_group = JsonConvert.DeserializeObject(Of List(Of Setfn_group_permissionModel))(objJoson("fn_group").ToString)
                    End If
                    adoConnection.ConnectionString = DbConString(smDbIP)
                    adoConnection.Open()
                    If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                        '判斷員工編號
                        Dim mEmp As New employee_t
                        If GetEmployeeData(adoConnection, mSetDepJobFnData.emp_num, "", mEmp) Then
                            '判斷部門是否存在
                            Dim mDep As New department_t
                            If GetDepartment(adoConnection, mSetDepJobFnData.dep_name.Trim, mDep) Then
                                '判斷職務是否存在
                                Dim mJob As New dep_job_title_t
                                If GetDepJobTitle(adoConnection, mDep.no, mSetDepJobFnData.job_name.Trim, mJob) Then
                                    '變更職務的平台權限設定狀態
                                    Dim sSql As String
                                    sSql = "SELECT * FROM dep_job_title_t WHERE no =" & mJob.no
                                    Dim adoDaJob As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                    Dim adoDsJob As New DataSet
                                    Dim adoDataRowJob As DataRow
                                    Dim adoCbJob As New MySqlConnector.MySqlCommandBuilder(adoDaJob)
                                    adoDaJob.Fill(adoDsJob, "dep_job_title_t")
                                    adoDaJob.UpdateCommand = adoCbJob.GetUpdateCommand
                                    adoDataRowJob = adoDsJob.Tables("dep_job_title_t").Rows(0)
                                    adoDataRowJob("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                                    adoDataRowJob("function_status") = mSetDepJobFnData.function_status
                                    adoDaJob.Update(adoDsJob.Tables("dep_job_title_t"))
                                    adoDsJob.Tables("dep_job_title_t").AcceptChanges()
                                    '新增平台權限備註資料
                                    sSql = "SELECT * FROM desc_job_function_t WHERE no = 0"
                                    Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                    Dim adoDsDesc As New DataSet
                                    Dim adoDataRowDesc As DataRow
                                    Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                                    adoDaDesc.Fill(adoDsDesc, "desc_job_function_t")
                                    adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                                    adoDataRowDesc = adoDsDesc.Tables("desc_job_function_t").NewRow
                                    If mSetDepJobFnData.function_desc.Trim = "" Then
                                        If mSetDepJobFnData.operatemode = "C" Then '新增平台權限
                                            adoDataRowDesc("description") = "新增平台權限"
                                        Else
                                            adoDataRowDesc("description") = "更新平台權限"
                                        End If
                                    Else
                                        adoDataRowDesc("description") = mSetDepJobFnData.function_desc
                                    End If
                                    adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                                    adoDataRowDesc("employee_num") = mEmp.no
                                    adoDataRowDesc("dep_job_title_no") = mJob.no
                                    adoDsDesc.Tables("desc_job_function_t").Rows.Add(adoDataRowDesc)
                                    adoDaDesc.Update(adoDsDesc.Tables("desc_job_function_t"))
                                    adoDsDesc.Tables("desc_job_function_t").AcceptChanges()
                                    If mSetDepJobFnData.operatemode = "U" Then '修改部門平台權限
                                        '判斷修改資料是否存在
                                        Dim bFlag As Boolean = False
                                        If mSetDepJobFnData.fn_group.Count > 0 Then
                                            'If mSetDepJobFnData.fn_group IsNot Nothing Then
                                            For ni = 0 To mSetDepJobFnData.fn_group.Count - 1 'L1 檢查
                                                Dim mFnGroup As New fn_group_t
                                                If GetFnGroup(adoConnection, mSetDepJobFnData.fn_group(ni).fn_group_no, mFnGroup) Then
                                                    For nj = 0 To mSetDepJobFnData.fn_group(ni).fn_page.Count - 1 'L2檢查
                                                        Dim mFnPage As New fn_page_t
                                                        If GetFnPage(adoConnection, mSetDepJobFnData.fn_group(ni).fn_page(nj).fn_page_no, mFnPage) Then
                                                            bFlag = True
                                                            For nk = 0 To mSetDepJobFnData.fn_group(ni).fn_page(nj).fn_list.Count - 1 'L3檢查
                                                                Dim mFnList As New fn_list_t
                                                                If GetFnList(adoConnection, mSetDepJobFnData.fn_group(ni).fn_page(nj).fn_list(nk).fn_list_no, mFnList) Then
                                                                    bFlag = True
                                                                Else
                                                                    adoConnection.Close()
                                                                    adoConnection.Dispose()
                                                                    adoConnection = Nothing
                                                                    mReturn.returnstatus = 0
                                                                    mReturn.returndescription = "編輯失敗：查無功能按鈕" 'M0020
                                                                    Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                                                    Return JsonConvert.SerializeObject(mReturn)
                                                                    bFlag = False
                                                                End If
                                                            Next
                                                        Else
                                                            adoConnection.Close()
                                                            adoConnection.Dispose()
                                                            adoConnection = Nothing
                                                            mReturn.returnstatus = 0
                                                            mReturn.returndescription = "編輯失敗：查無功能頁面" 'M0021
                                                            Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                                            Return JsonConvert.SerializeObject(mReturn)
                                                            bFlag = False
                                                        End If
                                                    Next
                                                    bFlag = True
                                                Else
                                                    adoConnection.Close()
                                                    adoConnection.Dispose()
                                                    adoConnection = Nothing
                                                    mReturn.returnstatus = 0
                                                    mReturn.returndescription = "編輯失敗：查無功能群組" 'M0022
                                                    Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                                    Return JsonConvert.SerializeObject(mReturn)
                                                    bFlag = False
                                                End If
                                            Next
                                        Else
                                            bFlag = True
                                            'sam 0215 更新
                                            'adoConnection.Close()
                                            'adoConnection.Dispose()
                                            'adoConnection = Nothing
                                            'mReturn.returnstatus = 0
                                            'mReturn.returndescription = "查無功能群組,不可更新"
                                            'Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                            'Return JsonConvert.SerializeObject(mReturn)
                                            'bFlag = False
                                        End If

                                        If bFlag Then
                                            '將要fn_group_t修正的權限先設為無效
                                            Dim sUpdateSql As String = ""
                                            Dim adoTraUpateCommand As New MySqlConnector.MySqlCommand
                                            adoTraUpateCommand.Connection = adoConnection
                                            adoTraUpateCommand.CommandTimeout = 0
                                            If mSetDepJobFnData.fn_group IsNot Nothing Then
                                                If mSetDepJobFnData.fn_group.Count > 0 Then
                                                    sUpdateSql = "UPDATE fn_group_sub_t SET permission=0 WHERE dep_job_title_no =" & mJob.no
                                                    adoTraUpateCommand.CommandText = sUpdateSql
                                                    adoTraUpateCommand.ExecuteNonQuery()
                                                    sSql = "SELECT * FROM fn_group_sub_t WHERE dep_job_title_no = " & mJob.no
                                                    Dim adoFn_group As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                                    Dim adoFn_grouppDataSet As New DataSet
                                                    Dim nFn_groupCount As Int32
                                                    adoFn_group.Fill(adoFn_grouppDataSet, "Fn_group")
                                                    nFn_groupCount = adoFn_grouppDataSet.Tables("Fn_group").Rows.Count
                                                    For ni = 0 To nFn_groupCount - 1
                                                        sUpdateSql = "UPDATE fn_page_sub_t SET permission=0 WHERE dep_job_title_no = " & mJob.no & " AND fn_group_no =" & adoFn_grouppDataSet.Tables("Fn_group").Rows(ni)("fn_group_no")
                                                        adoTraUpateCommand.CommandText = sUpdateSql
                                                        adoTraUpateCommand.ExecuteNonQuery()
                                                        sSql = "SELECT * FROM fn_page_sub_t WHERE dep_job_title_no = " & mJob.no & " AND fn_group_no = " & adoFn_grouppDataSet.Tables("Fn_group").Rows(ni)("fn_group_no")
                                                        Dim adoFn_page As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                                        Dim adoFn_pageDataSet As New DataSet
                                                        Dim nFn_pageCount As Int32
                                                        adoFn_page.Fill(adoFn_pageDataSet, "Fn_page")
                                                        nFn_pageCount = adoFn_pageDataSet.Tables("Fn_page").Rows.Count
                                                        For nj = 0 To nFn_pageCount - 1
                                                            sUpdateSql = "UPDATE fn_list_sub_t SET permission=0 WHERE dep_job_title_no =" & mJob.no & " AND fn_group_no =" & adoFn_grouppDataSet.Tables("Fn_group").Rows(ni)("fn_group_no") & " AND function_page_no =" & adoFn_pageDataSet.Tables("Fn_page").Rows(nj)("fn_page_no")
                                                            adoTraUpateCommand.CommandText = sUpdateSql
                                                            adoTraUpateCommand.ExecuteNonQuery()
                                                        Next
                                                    Next
                                                End If
                                                '更新職務權限(fn_group_t)
                                                For ni = 0 To mSetDepJobFnData.fn_group.Count - 1
                                                    sSql = "SELECT * FROM fn_group_sub_t WHERE dep_job_title_no = " & mJob.no & " AND fn_group_no =" & mSetDepJobFnData.fn_group(ni).fn_group_no
                                                    Dim adoDaFnGroup As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                                    Dim adoDsFnGroup As New DataSet
                                                    Dim adoDataRowFnGroup As DataRow
                                                    Dim adoCbFnGroup As New MySqlConnector.MySqlCommandBuilder(adoDaFnGroup)
                                                    adoDaFnGroup.Fill(adoDsFnGroup, "fn_group_t")
                                                    adoDaFnGroup.UpdateCommand = adoCbFnGroup.GetUpdateCommand
                                                    adoDataRowFnGroup = adoDsFnGroup.Tables("fn_group_t").Rows(0)
                                                    adoDataRowFnGroup("permission") = mSetDepJobFnData.fn_group(ni).permission
                                                    adoDaFnGroup.Update(adoDsFnGroup.Tables("fn_group_t"))
                                                    adoDsFnGroup.Tables("fn_group_t").AcceptChanges()
                                                    '更新職務權限(fn_page_t)
                                                    For nj = 0 To mSetDepJobFnData.fn_group(ni).fn_page.Count - 1
                                                        sSql = "SELECT * FROM fn_page_sub_t WHERE dep_job_title_no = " & mJob.no & " AND fn_group_no =" & mSetDepJobFnData.fn_group(ni).fn_group_no & " AND  fn_page_no =" & mSetDepJobFnData.fn_group(ni).fn_page(nj).fn_page_no
                                                        Dim adoDaFnPage As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                                        Dim adoDsFnPage As New DataSet
                                                        Dim adoDataRowFnPage As DataRow
                                                        Dim adoCbFnPage As New MySqlConnector.MySqlCommandBuilder(adoDaFnPage)
                                                        adoDaFnPage.Fill(adoDsFnPage, "fn_page_t")
                                                        adoDaFnPage.UpdateCommand = adoCbFnPage.GetUpdateCommand
                                                        adoDataRowFnPage = adoDsFnPage.Tables("fn_page_t").Rows(0)
                                                        adoDataRowFnPage("permission") = mSetDepJobFnData.fn_group(ni).fn_page(nj).permission
                                                        adoDaFnPage.Update(adoDsFnPage.Tables("fn_page_t"))
                                                        adoDsFnPage.Tables("fn_page_t").AcceptChanges()
                                                        '新增職務權限(fn_list_t)
                                                        For nk = 0 To mSetDepJobFnData.fn_group(ni).fn_page(nj).fn_list.Count - 1
                                                            sSql = "SELECT * FROM fn_list_sub_t WHERE dep_job_title_no = " & mJob.no & " AND fn_group_no =" & mSetDepJobFnData.fn_group(ni).fn_group_no & " AND  function_page_no =" & mSetDepJobFnData.fn_group(ni).fn_page(nj).fn_page_no & " AND fn_list_no =" & mSetDepJobFnData.fn_group(ni).fn_page(nj).fn_list(nk).fn_list_no
                                                            Dim adoDaFnList As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                                            Dim adoDsFnList As New DataSet
                                                            Dim adoDataRowFnList As DataRow
                                                            Dim adoCbFnList As New MySqlConnector.MySqlCommandBuilder(adoDaFnList)
                                                            adoDaFnList.Fill(adoDsFnList, "fn_list_t")
                                                            adoDaFnList.UpdateCommand = adoCbFnList.GetUpdateCommand
                                                            adoDataRowFnList = adoDsFnList.Tables("fn_list_t").Rows(0)
                                                            adoDataRowFnList("permission") = mSetDepJobFnData.fn_group(ni).fn_page(nj).fn_list(nk).permission
                                                            adoDaFnList.Update(adoDsFnList.Tables("fn_list_t"))
                                                            adoDsFnList.Tables("fn_list_t").AcceptChanges()
                                                        Next
                                                    Next
                                                Next
                                            Else
                                                sUpdateSql = "UPDATE fn_group_sub_t SET permission=0 WHERE dep_job_title_no =" & mJob.no
                                                adoTraUpateCommand.CommandText = sUpdateSql
                                                adoTraUpateCommand.ExecuteNonQuery()
                                            End If
                                            adoConnection.Close()
                                            adoConnection.Dispose()
                                            adoConnection = Nothing
                                            mReturn.returnstatus = 1
                                            mReturn.returndescription = "資料編輯完成"
                                            Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                            Return JsonConvert.SerializeObject(mReturn)
                                        Else
                                            adoConnection.Close()
                                            adoConnection.Dispose()
                                            adoConnection = Nothing
                                            mReturn.returnstatus = 0
                                            mReturn.returndescription = "編輯失敗：查無功能群組" 'M0022
                                            Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                            Return JsonConvert.SerializeObject(mReturn)
                                        End If
                                    Else
                                        adoConnection.Close()
                                        adoConnection.Dispose()
                                        adoConnection = Nothing
                                        mReturn.returnstatus = 0
                                        mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式" 'M1017
                                        Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                        Return JsonConvert.SerializeObject(mReturn)
                                    End If
                                Else
                                    adoConnection.Close()
                                    adoConnection.Dispose()
                                    adoConnection = Nothing
                                    mReturn.returnstatus = 0
                                    mReturn.returndescription = "查無職務名稱" 'M0013
                                    Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                    Return JsonConvert.SerializeObject(mReturn)
                                End If
                            Else
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                mReturn.returndescription = "查無部門名稱" 'M0012
                                Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "查無操作員工工號" 'M0014
                            Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "資料庫開啟失敗" 'M0002
                        Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If

                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[B_11_SetDepJobFn]" & "[Exception] :" & sJsonString & ";" & ex.Message)

            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯平台權限的資料異常 :" & ex.Message
            mReturn.returndescription = "編輯平台權限的資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
        Return ""
    End Function
    <WebMethod(Description:="取得門禁區域設定資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function B_13_GetDepJobAcc(dep_name As String, job_name As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = "" 'SQL 語法
        Dim mDepJobAcc As New GetDepJobAccModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[B_13_GetDepJobAcc]" & "step1." & "[Input] :" & "dep_name:" & dep_name & ";" & "job_name:" & job_name)
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                Dim mDep As New department_t
                Dim mJob As New dep_job_title_t
                If String.IsNullOrEmpty(dep_name) Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mDepJobAcc.returnstatus = 0
                    mDepJobAcc.returndescription = "部門名稱錯誤，請輸入正確的部門名稱" 'M1006
                    Call WriteLogFile(smLogFilePath, "[B_13_GetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobAcc))
                    Return JsonConvert.SerializeObject(mDepJobAcc)
                Else
                    If GetDepartment(adoConnection, dep_name, mDep) Then
                        sSqlWhere = sSqlWhere & " AND department_no =" & mDep.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mDepJobAcc.returnstatus = 0
                        mDepJobAcc.returndescription = "查無部門名稱" 'M0012
                        Call WriteLogFile(smLogFilePath, "[B_13_GetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobAcc))
                        Return JsonConvert.SerializeObject(mDepJobAcc)
                    End If
                End If
                If String.IsNullOrEmpty(job_name) Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mDepJobAcc.returnstatus = 0
                    mDepJobAcc.returndescription = "職務名稱錯誤，請輸入職務名稱" 'M1007
                    Call WriteLogFile(smLogFilePath, "[B_13_GetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobAcc))
                    Return JsonConvert.SerializeObject(mDepJobAcc)
                Else
                    If GetDepJobTitle(adoConnection, job_name, mJob) Then
                        sSqlWhere = sSqlWhere & " AND no =" & mJob.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mDepJobAcc.returnstatus = 0
                        mDepJobAcc.returndescription = "查無職務名稱" 'M0013
                        Call WriteLogFile(smLogFilePath, "[B_13_GetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobAcc))
                        Return JsonConvert.SerializeObject(mDepJobAcc)
                    End If
                End If
                '取得部門職務資料
                sSql = "SELECT * FROM dep_job_title_t WHERE 0=0 " & sSqlWhere
                Dim adoJob As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoJobDataSet As New DataSet
                Dim nJobCount As Int32
                adoJob.Fill(adoJobDataSet, "Job")
                nJobCount = adoJobDataSet.Tables("Job").Rows.Count
                If nJobCount <= 0 Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mDepJobAcc.returnstatus = 0
                    mDepJobAcc.returndescription = "查無部門職務資料" 'M0024
                    Call WriteLogFile(smLogFilePath, "[B_13_GetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobAcc))
                    Return JsonConvert.SerializeObject(mDepJobAcc)
                Else
                    '取得門禁權限
                    sSql = "SELECT * FROM access_ctl_permission_t WHERE 
                        dep_job_title_no = " & adoJobDataSet.Tables("Job").Rows(0)("no") & " ORDER BY access_ctl_list_no"
                    Dim adoAccess_Ctl As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoAccess_CtlDataSet As New DataSet
                    Dim nAccess_CtlCount As Int32
                    Dim mAccess_Ctl As New List(Of access_ctl_permissionModel)
                    adoAccess_Ctl.Fill(adoAccess_CtlDataSet, "access_ctl_permission_t")
                    nAccess_CtlCount = adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows.Count
                    For ni = 0 To nAccess_CtlCount - 1
                        '取得讀卡機資料
                        Dim mAccessCtlList As New access_ctl_list_t
                        Dim mDefaultSetting As New default_setting_t
                        Dim nFloor As Int32 = 0
                        Dim sArea_name As String = ""
                        If GetAccessCtlListData(adoConnection, adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows(ni)("access_ctl_list_no"), mAccessCtlList) Then
                            If GetDefaultSetting(adoConnection, mAccessCtlList.default_setting_no, mDefaultSetting) Then '取得樓層資料
                                nFloor = mDefaultSetting.floor
                            Else
                                nFloor = 0
                            End If
                            If mAccessCtlList.type = 0 Then
                                sArea_name = nFloor.ToString & "樓門禁位置"
                            Else
                                sArea_name = nFloor.ToString & "樓考勤位置"
                            End If
                            mAccess_Ctl.Add(New access_ctl_permissionModel() With {
                                    .area_name = sArea_name,
                                    .card_reader_num = mAccessCtlList.card_reader_num,
                                    .card_reader_name = mAccessCtlList.name,
                                    .access_ctl_permission = adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows(ni)("permission")
                                })
                        End If
                    Next
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mDepJobAcc.returnstatus = 1
                    mDepJobAcc.returndescription = "成功"
                    mDepJobAcc.dep_name = dep_name
                    mDepJobAcc.job_name = job_name
                    mDepJobAcc.access_status = adoJobDataSet.Tables("Job").Rows(0)("access_status")
                    mDepJobAcc.access_ctl_permission = mAccess_Ctl
                    Call WriteLogFile(smLogFilePath, "[B_13_GetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobAcc))
                    Return JsonConvert.SerializeObject(mDepJobAcc)
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mDepJobAcc.returnstatus = 0
                mDepJobAcc.returndescription = "開啟資料庫失敗" 'M0002
                Call WriteLogFile(smLogFilePath, "[B_13_GetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mDepJobAcc))
                Return JsonConvert.SerializeObject(mDepJobAcc)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[B_13_GetDepJobAcc]" & "[Exception] :" & "dep_name:" & dep_name & ";" & "job_name:" & job_name & ";" & ex.Message)
            mDepJobAcc.returnstatus = 0
            'mDepJobAcc.returndescription = "取得門禁區域設定資料異常 :" & ex.Message
            mDepJobAcc.returndescription = "取得門禁區域設定資料異常 : 請聯絡維護工程師" 'M0004
            Return JsonConvert.SerializeObject(mDepJobAcc)
        End Try
    End Function
    <WebMethod(Description:="編輯門禁權限資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function B_14_SetDepJobAcc(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料" 'M1015
                Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                '判斷編輯動作
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式" 'M1017
                    Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    '判斷欄位合理性
                    If String.IsNullOrEmpty(objJoson("emp_num")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "員工工號錯誤，請輸入員工工號" 'M1005
                        Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("dep_name")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "部門名稱錯誤，請輸入正確的部門名稱" 'M1006
                        Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("job_name")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "職務名稱錯誤，請輸入職務名稱" 'M1007
                        Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(objJoson("access_status")) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "門禁管理狀態錯誤，請輸入正確的門禁管理狀態" 'M1021
                        Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If

                    '取得編輯資料
                    Dim mSetDepJobAccData As New SetDepJobAccModel
                    mSetDepJobAccData.operatemode = objJoson("operatemode")
                    mSetDepJobAccData.emp_num = objJoson("emp_num")
                    mSetDepJobAccData.dep_name = objJoson("dep_name")
                    mSetDepJobAccData.job_name = objJoson("job_name")
                    mSetDepJobAccData.access_status = objJoson("access_status")
                    mSetDepJobAccData.access_description = objJoson("access_description")
                    If objJoson("access_ctl_permission") IsNot Nothing Then
                        mSetDepJobAccData.access_ctl_permission = JsonConvert.DeserializeObject(Of List(Of access_permissionModel))(objJoson("access_ctl_permission").ToString)
                    End If
                    adoConnection.ConnectionString = DbConString(smDbIP)
                    adoConnection.Open()
                    If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                        '判斷員工編號
                        Dim mEmp As New employee_t
                        If GetEmployeeData(adoConnection, mSetDepJobAccData.emp_num, "", mEmp) Then
                            '判斷部門是否存在
                            Dim mDep As New department_t
                            If GetDepartment(adoConnection, mSetDepJobAccData.dep_name.Trim, mDep) Then
                                '判斷職務是否存在
                                Dim mJob As New dep_job_title_t
                                If GetDepJobTitle(adoConnection, mDep.no, mSetDepJobAccData.job_name.Trim, mJob) Then
                                    '判斷門禁是否有門禁預設值
                                    Dim mAcc As New access_ctl_permission_t
                                    If GetAccessPermission(adoConnection, mJob.no, mAcc) Then
                                        '變更職務的權限設定狀態
                                        Dim sSql As String
                                        sSql = "SELECT * FROM dep_job_title_t WHERE no =" & mJob.no
                                        Dim adoDaJob As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                        Dim adoDsJob As New DataSet
                                        Dim adoDataRowJob As DataRow
                                        Dim adoCbJob As New MySqlConnector.MySqlCommandBuilder(adoDaJob)
                                        adoDaJob.Fill(adoDsJob, "dep_job_title_t")
                                        adoDaJob.UpdateCommand = adoCbJob.GetUpdateCommand
                                        adoDataRowJob = adoDsJob.Tables("dep_job_title_t").Rows(0)
                                        adoDataRowJob("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                                        adoDataRowJob("access_status") = mSetDepJobAccData.access_status
                                        adoDaJob.Update(adoDsJob.Tables("dep_job_title_t"))
                                        adoDsJob.Tables("dep_job_title_t").AcceptChanges()
                                        '新增門禁權限備註資料
                                        sSql = "SELECT * FROM desc_job_access_t WHERE no = 0"
                                        Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                        Dim adoDsDesc As New DataSet
                                        Dim adoDataRowDesc As DataRow
                                        Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                                        adoDaDesc.Fill(adoDsDesc, "desc_job_access_t")
                                        adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                                        adoDataRowDesc = adoDsDesc.Tables("desc_job_access_t").NewRow
                                        If mSetDepJobAccData.access_description.Trim = "" Then
                                            If mSetDepJobAccData.operatemode = "C" Then '新增門禁權限
                                                adoDataRowDesc("description") = "新增門禁權限"
                                            Else
                                                adoDataRowDesc("description") = "更新門禁權限"
                                            End If
                                        Else
                                            adoDataRowDesc("description") = mSetDepJobAccData.access_description
                                        End If
                                        adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                                        adoDataRowDesc("employee_num") = mEmp.no
                                        adoDataRowDesc("dep_job_title_no") = mJob.no
                                        adoDsDesc.Tables("desc_job_access_t").Rows.Add(adoDataRowDesc)
                                        adoDaDesc.Update(adoDsDesc.Tables("desc_job_access_t"))
                                        adoDsDesc.Tables("desc_job_access_t").AcceptChanges()
                                        If mSetDepJobAccData.operatemode = "U" Then '修改門禁平台權限
                                            '將要access_ctl_permission_t修正的權限先設為無效
                                            Dim sUpdateSql As String = ""
                                            Dim adoTraUpateCommand As New MySqlConnector.MySqlCommand
                                            adoTraUpateCommand.Connection = adoConnection
                                            adoTraUpateCommand.CommandTimeout = 0
                                            If mSetDepJobAccData.access_ctl_permission IsNot Nothing Then
                                                If mSetDepJobAccData.access_ctl_permission.Count >= 0 Then
                                                    sUpdateSql = "UPDATE access_ctl_permission_t SET permission=0 WHERE dep_job_title_no =" & mJob.no
                                                    adoTraUpateCommand.CommandText = sUpdateSql
                                                    adoTraUpateCommand.ExecuteNonQuery()
                                                End If
                                                '判斷修改資料是否存在
                                                For ni = 0 To mSetDepJobAccData.access_ctl_permission.Count - 1
                                                    Dim mAccCtl As New access_ctl_list_t
                                                    Dim bFlag As Boolean = GetAccessCtlListData(adoConnection, mSetDepJobAccData.access_ctl_permission(ni).card_reader_num, mAccCtl)
                                                    sSql = "SELECT * FROM access_ctl_permission_t WHERE dep_job_title_no=" & mJob.no & " AND access_ctl_list_no =" & mAccCtl.no
                                                    Dim adoDaAccessPermission As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                                    Dim adoDsAccessPermission As New DataSet
                                                    Dim adoDataRowAccessPermission As DataRow
                                                    Dim adoCbAccessPermission As New MySqlConnector.MySqlCommandBuilder(adoDaAccessPermission)
                                                    adoDaAccessPermission.Fill(adoDsAccessPermission, "access_ctl_permission_t")
                                                    Dim lAccCnt As Long = adoDsAccessPermission.Tables("access_ctl_permission_t").Rows.Count
                                                    For nj = 0 To lAccCnt - 1
                                                        adoDaAccessPermission.UpdateCommand = adoCbAccessPermission.GetUpdateCommand
                                                        adoDataRowAccessPermission = adoDsAccessPermission.Tables("access_ctl_permission_t").Rows(nj)
                                                        adoDataRowAccessPermission("permission") = mSetDepJobAccData.access_ctl_permission(ni).access_ctl_permission
                                                        adoDaAccessPermission.Update(adoDsAccessPermission.Tables("access_ctl_permission_t"))
                                                        adoDsAccessPermission.Tables("access_ctl_permission_t").AcceptChanges()
                                                    Next
                                                Next
                                            Else
                                                sUpdateSql = "UPDATE access_ctl_permission_t SET permission=0 WHERE dep_job_title_no =" & mJob.no
                                                adoTraUpateCommand.CommandText = sUpdateSql
                                                adoTraUpateCommand.ExecuteNonQuery()
                                            End If
                                            adoConnection.Close()
                                            adoConnection.Dispose()
                                            adoConnection = Nothing
                                            mReturn.returnstatus = 1
                                            mReturn.returndescription = "資料編輯完成"
                                            Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                            Return JsonConvert.SerializeObject(mReturn)
                                        Else
                                            adoConnection.Close()
                                            adoConnection.Dispose()
                                            adoConnection = Nothing
                                            mReturn.returnstatus = 0
                                            mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式" 'M1017
                                            Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                            Return JsonConvert.SerializeObject(mReturn)
                                        End If
                                    Else
                                        adoConnection.Close()
                                        adoConnection.Dispose()
                                        adoConnection = Nothing
                                        mReturn.returnstatus = 0
                                        mReturn.returndescription = "更新失敗：查無門禁權限" 'M0025
                                        Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                        Return JsonConvert.SerializeObject(mReturn)
                                    End If

                                Else
                                    adoConnection.Close()
                                    adoConnection.Dispose()
                                    adoConnection = Nothing
                                    mReturn.returnstatus = 0
                                    mReturn.returndescription = "查無職務名稱" 'M0013
                                    Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                    Return JsonConvert.SerializeObject(mReturn)
                                End If
                            Else
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                mReturn.returndescription = "查無部門名稱" 'M0012
                                Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "查無員工資料" 'M0007
                            Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "資料庫開啟失敗" 'M0002
                        Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If

                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[B_14_SetDepJobAcc]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯門禁權限資料異常 :" & ex.Message
            mReturn.returndescription = "編輯門禁權限資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得平台權限備註資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function B_15_GetDesc(querytype As Int32, dep_name As String, job_name As String, emp_name As String, emp_sn As String, start_datetime As String, end_datetime As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim sSqlJobDec As String = ""
        Dim sSqlJobFnDec As String = ""
        Dim sSqlJobAccDec As String = ""
        Dim sSqlEmpDec As String = ""
        Dim sSqlDepWhere As String = ""
        Dim sSqlJobWhere As String = ""
        Dim sSqlEmpWhere As String = ""
        Dim mGetDesc As New GetDescModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[B_15_GetDesc]" & "step1." & "[Input] :" & "querytype:" & querytype & ";" & "dep_name:" & dep_name & ";" & "job_name:" & job_name & ";" & "emp_name:" & emp_name & ";" & "emp_sn:" & emp_sn & ";" & "start_datetime:" & start_datetime & ";" & "end_datetime:" & end_datetime)
            If querytype < 1 Or querytype > 4 Then
                mGetDesc.returnstatus = 0
                mGetDesc.returndescription = "查詢類別錯誤" 'M0026
                Call WriteLogFile(smLogFilePath, "[B_15_GetDesc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetDesc))
                Return JsonConvert.SerializeObject(mGetDesc)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '部門備註的查詢條件
                If dep_name.Trim = "" Then
                    sSqlDepWhere = sSqlDepWhere & ""
                Else
                    If dep_name.Trim = "ALL" Then
                        sSqlDepWhere = sSqlDepWhere & ""
                    Else
                        Dim mDep As New department_t '取得部門編號
                        If GetDepartment(adoConnection, dep_name, mDep) Then
                            sSqlDepWhere = sSqlDepWhere & " AND depjob.department_no=" & mDep.no
                        Else
                            sSqlDepWhere = sSqlDepWhere & ""
                        End If
                    End If
                End If
                '職務備註的查詢條件
                If job_name.Trim = "" Then
                    sSqlJobWhere = sSqlJobWhere & ""
                Else
                    If job_name.Trim = "ALL" Then
                        sSqlJobWhere = sSqlJobWhere & ""
                    Else
                        sSqlJobWhere = sSqlDepWhere & " AND depjob.job_name='" & job_name & "'"
                    End If
                End If

                '員工備註的查詢條件
                If emp_name.Trim = "" Then
                    sSqlEmpWhere = sSqlEmpWhere & ""
                Else
                    If emp_name.Trim = "ALL" Then
                        sSqlEmpWhere = sSqlEmpWhere & ""
                    Else
                        'employee_t 取得 like no 資料
                        If adoConnection.State = ConnectionState.Open Then
                            sSql = "SELECT no FROM employee_t WHERE name like '%" & emp_name.Trim & "%'"
                            Dim adoEmp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoEmpDataSet As New DataSet
                            Dim nEmpCount As Int32
                            adoEmp.Fill(adoEmpDataSet, "employee_t")
                            nEmpCount = adoEmpDataSet.Tables("employee_t").Rows.Count
                            If nEmpCount > 0 Then
                                Dim sTemp As String = ""
                                For ni = 0 To nEmpCount - 1
                                    If ni = nEmpCount - 1 Then
                                        sTemp = sTemp & adoEmpDataSet.Tables("employee_t").Rows(ni)("no")
                                    Else
                                        sTemp = sTemp & adoEmpDataSet.Tables("employee_t").Rows(ni)("no") & ","
                                    End If
                                Next
                                sSqlEmpWhere = sSqlEmpWhere & " AND employee_no in (" & sTemp & ")"
                            Else
                                sSqlEmpWhere = sSqlEmpWhere & ""
                            End If
                        Else
                            sSqlEmpWhere = sSqlEmpWhere & ""
                        End If
                    End If
                End If
                If emp_sn.Trim = "" Then
                    sSqlEmpWhere = sSqlEmpWhere & ""
                Else
                    If emp_sn.Trim = "ALL" Then
                        sSqlEmpWhere = sSqlEmpWhere & ""
                    Else
                        Dim mEmp As New employee_t '取得員工編號
                        If GetEmployeeData(adoConnection, emp_sn, "", mEmp) Then
                            sSqlEmpWhere = sSqlEmpWhere & " AND employee_no=" & mEmp.no
                        Else
                            sSqlEmpWhere = sSqlEmpWhere & ""
                        End If
                    End If
                End If
                Select Case querytype '1 : 員工備註 2: 權限備註 3: 門禁備註 4: 職務備註
                    Case 1 '1 : 員工備註
                        sSqlEmpDec = "SELECT * FROM desc_employee_t WHERE 0=0 "
                        sSqlEmpDec = sSqlEmpDec & sSqlEmpWhere
                        If String.IsNullOrEmpty(start_datetime) = False Then
                            sSqlEmpDec = sSqlEmpDec & " AND created_t>='" & start_datetime & "'"
                        End If
                        If String.IsNullOrEmpty(end_datetime) = False Then
                            sSqlEmpDec = sSqlEmpDec & " AND created_t<='" & end_datetime & "'"
                        End If
                    Case 2 '2: 權限備註
                        sSqlJobFnDec = "SELECT fndesc.* FROM dep_job_title_t as depjob INNER JOIN desc_job_function_t as fndesc ON ( depjob.no = fndesc.dep_job_title_no ) WHERE 0=0 "
                        sSqlJobFnDec = sSqlJobFnDec & sSqlDepWhere & sSqlJobWhere
                        If String.IsNullOrEmpty(start_datetime) = False Then
                            sSqlJobFnDec = sSqlJobFnDec & " AND fndesc.created_t>='" & start_datetime & "'"
                        End If
                        If String.IsNullOrEmpty(end_datetime) = False Then
                            sSqlJobFnDec = sSqlJobFnDec & " AND fndesc.created_t<='" & end_datetime & "'"
                        End If
                    Case 3 '3: 門禁備註
                        sSqlJobAccDec = "SELECT accdesc.* FROM dep_job_title_t as depjob INNER JOIN desc_job_access_t as accdesc ON ( depjob.no = accdesc.dep_job_title_no ) WHERE 0=0 "
                        sSqlJobAccDec = sSqlJobAccDec & sSqlDepWhere & sSqlJobWhere
                        If String.IsNullOrEmpty(start_datetime) = False Then
                            sSqlJobAccDec = sSqlJobAccDec & " AND accdesc.created_t>='" & start_datetime & "'"
                        End If
                        If String.IsNullOrEmpty(end_datetime) = False Then
                            sSqlJobAccDec = sSqlJobAccDec & " AND accdesc.created_t<='" & end_datetime & "'"
                        End If
                    Case 4 '4: 職務備註
                        sSqlJobDec = "SELECT jobdesc.* FROM dep_job_title_t as depjob INNER JOIN desc_job_t as jobdesc ON ( depjob.no = jobdesc.dep_job_title_no ) WHERE 0=0 "
                        sSqlJobDec = sSqlJobDec & sSqlDepWhere & sSqlJobWhere
                        If String.IsNullOrEmpty(start_datetime) = False Then
                            sSqlJobDec = sSqlJobDec & " AND jobdesc.created_t>='" & start_datetime & "'"
                        End If
                        If String.IsNullOrEmpty(end_datetime) = False Then
                            sSqlJobDec = sSqlJobDec & " AND jobdesc.created_t<='" & end_datetime & "'"
                        End If
                End Select
                Dim mDepJobList As New List(Of List_DescModel)
                Dim mJobFnList As New List(Of List_DescModel)
                Dim mJobAccList As New List(Of List_DescModel)
                Dim mEmpList As New List(Of List_Desc_EmpModel)
                If String.IsNullOrEmpty(sSqlJobDec) = False Then
                    Dim adoList As New MySqlConnector.MySqlDataAdapter(sSqlJobDec, adoConnection)
                    Dim adoListDataSet As New DataSet
                    Dim nListCount As Int32
                    adoList.Fill(adoListDataSet, "DescList")
                    nListCount = adoListDataSet.Tables("DescList").Rows.Count
                    '職務備註
                    For ni = 0 To nListCount - 1
                        Dim mNewEmp As New employee_t
                        Dim bFlagTemp As Boolean
                        Dim dCreated As DateTime
                        dCreated = adoListDataSet.Tables("DescList").Rows(ni)("created_t")
                        bFlagTemp = GetEmployeeData(adoConnection, adoListDataSet.Tables("DescList").Rows(ni)("employee_num"), mNewEmp)
                        Dim mJobTemp As New dep_job_title_t
                        bFlagTemp = GetDepJobTitle(adoConnection, adoListDataSet.Tables("DescList").Rows(ni)("dep_job_title_no"), mJobTemp)
                        Dim mDepTemp As New department_t
                        bFlagTemp = GetDepartment(adoConnection, mJobTemp.department_no, mDepTemp)
                        mDepJobList.Add(New List_DescModel() With {
                                    .emp_name = mNewEmp.name,
                                    .created_t = dCreated.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .description = adoListDataSet.Tables("DescList").Rows(ni)("description") & " , 部門職務:" & mDepTemp.department_name & "/" & mJobTemp.job_name
                                    })
                    Next
                End If
                If String.IsNullOrEmpty(sSqlJobFnDec) = False Then
                    Dim adoListA As New MySqlConnector.MySqlDataAdapter(sSqlJobFnDec, adoConnection)
                    Dim adoListADataSet As New DataSet
                    Dim nListCountA As Int32
                    adoListA.Fill(adoListADataSet, "DescListA")
                    nListCountA = adoListADataSet.Tables("DescListA").Rows.Count
                    '權限備註
                    For ni = 0 To nListCountA - 1
                        Dim mNewEmp As New employee_t
                        Dim bFlagTemp As Boolean
                        Dim dCreated As DateTime
                        dCreated = adoListADataSet.Tables("DescListA").Rows(ni)("created_t")
                        bFlagTemp = GetEmployeeData(adoConnection, adoListADataSet.Tables("DescListA").Rows(ni)("employee_num"), mNewEmp)
                        Dim mJobTemp As New dep_job_title_t
                        bFlagTemp = GetDepJobTitle(adoConnection, adoListADataSet.Tables("DescListA").Rows(ni)("dep_job_title_no"), mJobTemp)
                        Dim mDepTemp As New department_t
                        bFlagTemp = GetDepartment(adoConnection, mJobTemp.department_no, mDepTemp)
                        mJobFnList.Add(New List_DescModel() With {
                                    .emp_name = mNewEmp.name,
                                    .created_t = dCreated.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .description = adoListADataSet.Tables("DescListA").Rows(ni)("description") & " , 部門職務:" & mDepTemp.department_name & "/" & mJobTemp.job_name
                                    })
                    Next
                End If
                If String.IsNullOrEmpty(sSqlJobAccDec) = False Then
                    Dim adoListB As New MySqlConnector.MySqlDataAdapter(sSqlJobAccDec, adoConnection)
                    Dim adoListBDataSet As New DataSet
                    Dim nListCountB As Int32
                    adoListB.Fill(adoListBDataSet, "DescListB")
                    nListCountB = adoListBDataSet.Tables("DescListB").Rows.Count
                    '門禁備註
                    For ni = 0 To nListCountB - 1
                        Dim mNewEmp As New employee_t
                        Dim bFlagTemp As Boolean
                        Dim dCreated As DateTime

                        dCreated = adoListBDataSet.Tables("DescListB").Rows(ni)("created_t")
                        bFlagTemp = GetEmployeeData(adoConnection, adoListBDataSet.Tables("DescListB").Rows(ni)("employee_num"), mNewEmp)
                        Dim mJobTemp As New dep_job_title_t
                        bFlagTemp = GetDepJobTitle(adoConnection, adoListBDataSet.Tables("DescListB").Rows(ni)("dep_job_title_no"), mJobTemp)
                        Dim mDepTemp As New department_t
                        bFlagTemp = GetDepartment(adoConnection, mJobTemp.department_no, mDepTemp)
                        mJobAccList.Add(New List_DescModel() With {
                                    .emp_name = mNewEmp.name,
                                    .created_t = dCreated.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .description = adoListBDataSet.Tables("DescListB").Rows(ni)("description") & " , 部門職務:" & mDepTemp.department_name & "/" & mJobTemp.job_name
                                    })
                    Next
                End If
                If String.IsNullOrEmpty(sSqlEmpDec) = False Then
                    Dim adoListEmp As New MySqlConnector.MySqlDataAdapter(sSqlEmpDec, adoConnection)
                    Dim adoListEmpDataSet As New DataSet
                    Dim nListCountEmp As Int32
                    adoListEmp.Fill(adoListEmpDataSet, "Emp")
                    nListCountEmp = adoListEmpDataSet.Tables("Emp").Rows.Count
                    '員工備註
                    For ni = 0 To nListCountEmp - 1
                        Dim mNewEmp As New employee_t
                        Dim mNewEmpA As New employee_t
                        Dim bFlagTemp As Boolean
                        Dim dCreated As DateTime
                        dCreated = adoListEmpDataSet.Tables("Emp").Rows(ni)("created_t")
                        bFlagTemp = GetEmployeeData(adoConnection, adoListEmpDataSet.Tables("Emp").Rows(ni)("employee_num"), mNewEmp)
                        bFlagTemp = GetEmployeeData(adoConnection, adoListEmpDataSet.Tables("Emp").Rows(ni)("employee_no"), mNewEmpA)
                        Dim mTmpEmpGrp As New emp_group_t
                        bFlagTemp = GetEmp_group(adoConnection, adoListEmpDataSet.Tables("Emp").Rows(ni)("employee_no"), mTmpEmpGrp)
                        Dim mJobTemp As New dep_job_title_t
                        bFlagTemp = GetDepJobTitle(adoConnection, mTmpEmpGrp.dep_job_title_no, mJobTemp)
                        Dim mDepTemp As New department_t
                        bFlagTemp = GetDepartment(adoConnection, mTmpEmpGrp.department_no, mDepTemp)
                        mEmpList.Add(New List_Desc_EmpModel() With {
                                    .emp_name = mNewEmpA.name,
                                    .emp_login_name = mNewEmp.name,
                                    .created_t = dCreated.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .description = adoListEmpDataSet.Tables("Emp").Rows(ni)("description") & " , 部門職務:" & mDepTemp.department_name & "/" & mJobTemp.job_name & "/" & mNewEmpA.employee_sn & "/" & mNewEmpA.name
                                    })
                    Next
                End If
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetDesc.returnstatus = 1
                mGetDesc.returndescription = "成功"
                mGetDesc.desc_emp = mEmpList
                mGetDesc.desc_job_function = mJobFnList
                mGetDesc.desc_job_access = mJobAccList
                mGetDesc.desc_job = mDepJobList
                Call WriteLogFile(smLogFilePath, "[B_15_GetDesc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetDesc))
                Return JsonConvert.SerializeObject(mGetDesc)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetDesc.returnstatus = 0
                mGetDesc.returndescription = "開啟資料庫失敗" 'M0002
                Call WriteLogFile(smLogFilePath, "[B_15_GetDesc]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetDesc))
                Return JsonConvert.SerializeObject(mGetDesc)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[B_15_GetDesc]" & "[Exception] :" & "querytype:" & querytype & ";" & "dep_name:" & dep_name & ";" & "job_name:" & job_name & ";" & "emp_name:" & emp_name & ";" & "emp_sn:" & emp_sn & ";" & "start_datetime:" & start_datetime & ";" & "end_datetime:" & end_datetime & ";" & ex.Message)
            mGetDesc.returnstatus = 0
            'mGetDesc.returndescription = "取得平台權限備註資料異常 :" & ex.Message
            mGetDesc.returndescription = "取得平台權限備註資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetDesc)
        End Try
    End Function
    <WebMethod(Description:="取得弱電告警訊息")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_01_GetAlertMsg(fncode As Int32) As String
        Dim sSql As String 'SQL 語法
        Dim mReturn As New GetPbxUrgentListModel
        Dim dStart As DateTime = Now.AddMinutes(-3)
        Dim dEnd As DateTime = Now
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_01_GetAlertMsg]" & "step1." & "[Input] :" & "fncode:" & fncode)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(fncode) Then
                mReturn.returnstatus = 0
                mReturn.refreshstatus = 0
                mReturn.returndescription = "查詢條件錯誤，請輸入查詢條件" 'M1014
                Call WriteLogFile(smLogFilePath, "[C_01_GetAlertMsg]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '判斷欄位合理性
                If fncode < 0 And fncode > 2 Then
                    mReturn.returnstatus = 0
                    mReturn.refreshstatus = 0
                    mReturn.returndescription = "查詢條件錯誤，請輸入查詢條件" 'M1014
                    Call WriteLogFile(smLogFilePath, "[C_01_GetAlertMsg]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.ConnectionString = DbConString(smDbIP)
                    adoConnection.Open()
                    If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                        Select Case fncode
                            Case 0 '0:GetEmergencyMsg 緊急求救訊息
                                '取得Page_ReFresh  0 不用重整(off)  1 頁面重整(on)
                                sSql = "SELECT * FROM refresh_page_t WHERE refresh_type =1 "
                                Dim adoRefresh As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoRefreshDataSet As New DataSet
                                Dim nRefreshCount As Int32
                                Dim nCycal As Int32 = 0
                                adoRefresh.Fill(adoRefreshDataSet, "refresh_page_t")
                                nRefreshCount = adoRefreshDataSet.Tables("refresh_page_t").Rows.Count
                                mReturn.refreshstatus = adoRefreshDataSet.Tables("refresh_page_t").Rows(0)("refresh_status")
                                nCycal = adoRefreshDataSet.Tables("refresh_page_t").Rows(0)("cycle_time")
                                adoRefresh.Dispose()
                                adoRefreshDataSet.Dispose()
                                adoRefresh = Nothing
                                adoRefreshDataSet = Nothing
                                '設定Page_ReFresh 0 不用重整(off)  1 頁面重整(on)
                                nCycal = 0 - nCycal
                                Dim sUpdateSql As String = ""
                                Dim dTmp As DateTime = Now.AddSeconds(nCycal)
                                Dim adoTraUpateCommand As New MySqlConnector.MySqlCommand
                                adoTraUpateCommand.Connection = adoConnection
                                adoTraUpateCommand.CommandTimeout = 0
                                sUpdateSql = "UPDATE refresh_page_t SET refresh_status=0,modify_t='" & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") & "' WHERE refresh_type =1 AND modify_t<='" & dTmp.ToString("yyyy-MM-dd HH:mm:ss") & "'"
                                adoTraUpateCommand.CommandText = sUpdateSql
                                adoTraUpateCommand.ExecuteNonQuery()
                                adoTraUpateCommand.Dispose()
                                adoTraUpateCommand = Nothing
                                '取得警急求救紀錄
                                sSql = "SELECT ext_num,ip_address FROM pbx_urgent_t WHERE event_status =1  AND created_t<='" & dEnd.ToString("yyyy-MM-dd HH:mm:ss") & "'  GROUP BY ext_num,ip_address"
                                Dim adoPbxAlert As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoPbxAlertDataSet As New DataSet
                                Dim nPbxAlertCount As Int32
                                adoPbxAlert.Fill(adoPbxAlertDataSet, "pbx_urgent_t")
                                nPbxAlertCount = adoPbxAlertDataSet.Tables("pbx_urgent_t").Rows.Count
                                Dim mPbxUrgentlst As New List(Of PbxUrgentListModel)
                                Dim sPbxAlert As String = ""
                                If nPbxAlertCount <= 0 Then
                                    mReturn.returnstatus = 1
                                    mReturn.returndescription = "目前沒有警急求救告警" 'M0034
                                    mReturn.pbxurgentlist = mPbxUrgentlst
                                Else
                                    For ni = 0 To nPbxAlertCount - 1
                                        '取得分機號碼位置中文
                                        Dim mPbxMap As New pbx_map_t
                                        If GetPbxMap(adoConnection, adoPbxAlertDataSet.Tables("pbx_urgent_t").Rows(ni)("ext_num"), adoPbxAlertDataSet.Tables("pbx_urgent_t").Rows(ni)("ip_address"), mPbxMap) Then
                                            sPbxAlert = sPbxAlert & mPbxMap.explanation & " ;"
                                        Else
                                            sPbxAlert = sPbxAlert & "分機:" & adoPbxAlertDataSet.Tables("pbx_urgent_t").Rows(ni)("ext_num") & " 緊急求救;" 'M0037
                                        End If
                                    Next
                                    sSql = "SELECT ext_num FROM pbx_urgent_t WHERE alarm_status=1 AND created_t<='" & dEnd.ToString("yyyy-MM-dd HH:mm:ss") & "'  GROUP BY ext_num "
                                    Dim adoUrgent As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                    Dim adoUrgentDataSet As New DataSet
                                    Dim nUrgentCount As Int32
                                    adoUrgent.Fill(adoUrgentDataSet, "pbx_urgent_t")
                                    nUrgentCount = adoUrgentDataSet.Tables("pbx_urgent_t").Rows.Count
                                    For ni = 0 To nUrgentCount - 1
                                        '取得分機號碼位置中文
                                        Dim mPbxMap As New pbx_map_t
                                        mPbxUrgentlst.Add(New PbxUrgentListModel() With {
                                                       .ext_num = adoUrgentDataSet.Tables("pbx_urgent_t").Rows(ni)("ext_num"),
                                                       .alertmsg = sPbxAlert
                                                       })
                                    Next
                                    mReturn.returnstatus = 1
                                    mReturn.returndescription = sPbxAlert
                                    mReturn.pbxurgentlist = mPbxUrgentlst
                                    adoUrgent.Dispose()
                                    adoUrgentDataSet.Dispose()
                                    adoUrgent = Nothing
                                    adoUrgentDataSet = Nothing
                                    Call WriteLogFile(smLogFilePath, "[C_01_GetAlertMsg]" & "step2." & "[Set Nothing] :" & "adoUrgent" & ";" & "adoUrgentDataSet")
                                End If
                                adoPbxAlert.Dispose()
                                adoPbxAlertDataSet.Dispose()
                                adoPbxAlert = Nothing
                                adoPbxAlertDataSet = Nothing
                                Call WriteLogFile(smLogFilePath, "[C_01_GetAlertMsg]" & "step2." & "[Set Nothing] :" & "adoPbxAlert" & ";" & "adoPbxAlertDataSet")
                            Case 1 '1: GetTemperatureMsg 體溫偵測異常訊息
                                '取得體溫偵測異常訊息紀錄
                                sSql = "SELECT * FROM thermal_record_t WHERE check_status =0 AND modify_t>='" & dStart.ToString("yyyy-MM-dd HH:mm:ss") & "' AND modify_t<='" & dEnd.ToString("yyyy-MM-dd HH:mm:ss") & "' ORDER BY modify_t"
                                Dim adoTmAlert As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoTmAlertDataSet As New DataSet
                                Dim nTmAlertCount As Int32
                                adoTmAlert.Fill(adoTmAlertDataSet, "thermal_record_t")
                                nTmAlertCount = adoTmAlertDataSet.Tables("thermal_record_t").Rows.Count
                                Dim mPbxUrgentlst As New List(Of PbxUrgentListModel)
                                Dim sTmAlert As String = ""
                                If nTmAlertCount <= 0 Then
                                    mReturn.returnstatus = 1
                                    mReturn.refreshstatus = 0
                                    mReturn.returndescription = "目前沒有偵測體溫告警" 'M0035
                                    mReturn.pbxurgentlist = mPbxUrgentlst
                                Else
                                    For ni = 0 To nTmAlertCount - 1
                                        '取得體溫位置中文
                                        Dim mTmMap As New thermal_t
                                        If GetThermal(adoConnection, adoTmAlertDataSet.Tables("thermal_record_t").Rows(ni)("ip_address"), mTmMap) Then
                                            Dim mDef As New default_setting_t
                                            Dim bFalg As Boolean
                                            bFalg = GetDefaultSetting(adoConnection, mTmMap.default_setting_no, mDef)
                                            Dim dTemp As DateTime = adoTmAlertDataSet.Tables("thermal_record_t").Rows(ni)("modify_t")
                                            sTmAlert = sTmAlert & dTemp.ToString("yyyy-MM-dd HH:mm:ss") & ":" & mDef.floor & "樓" & mTmMap.name & "偵測體溫異常;" 'M0038
                                        Else
                                            Dim dTemp As DateTime = adoTmAlertDataSet.Tables("thermal_record_t").Rows(ni)("modify_t")
                                            sTmAlert = sTmAlert & dTemp.ToString("yyyy-MM-dd HH:mm:ss") & ":" & adoTmAlertDataSet.Tables("thermal_record_t").Rows(ni)("ip_address") & "偵測體溫異常;" 'M0038
                                        End If
                                    Next
                                    mReturn.returnstatus = 1
                                    mReturn.refreshstatus = 0
                                    mReturn.returndescription = sTmAlert
                                    mReturn.pbxurgentlist = mPbxUrgentlst
                                End If
                                adoTmAlert.Dispose()
                                adoTmAlertDataSet.Dispose()
                                adoTmAlert = Nothing
                                adoTmAlertDataSet = Nothing
                                Call WriteLogFile(smLogFilePath, "[C_01_GetAlertMsg]" & "step2." & "[Set Nothing] :" & "adoTmAlert" & ";" & "adoTmAlertDataSet")
                            Case 2 '2: GetEmergencyMsg 環控偵測異常訊息
                                '取得環控偵測異常訊息紀錄
                                sSql = "SELECT * FROM iot_record_t WHERE status =0 AND created_t>='" & dStart.ToString("yyyy-MM-dd HH:mm:ss") & "' AND created_t<='" & dEnd.ToString("yyyy-MM-dd HH:mm:ss") & "' ORDER BY created_t"
                                Dim adoIotAlert As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoIotAlertDataSet As New DataSet
                                Dim nIotAlertCount As Int32
                                adoIotAlert.Fill(adoIotAlertDataSet, "iot_record_t")
                                nIotAlertCount = adoIotAlertDataSet.Tables("iot_record_t").Rows.Count
                                Dim mPbxUrgentlst As New List(Of PbxUrgentListModel)
                                Dim sIotAlert As String = ""
                                If nIotAlertCount <= 0 Then
                                    mReturn.returnstatus = 1
                                    mReturn.refreshstatus = 0
                                    mReturn.returndescription = "目前沒有環控偵測告警" 'M0036
                                    mReturn.pbxurgentlist = mPbxUrgentlst
                                Else
                                    For ni = 0 To nIotAlertCount - 1
                                        '取得環控位置中文
                                        Dim mIotMap As New iot_t
                                        Dim sIot As String = ""
                                        If GetIot(adoConnection, adoIotAlertDataSet.Tables("iot_record_t").Rows(ni)("iot_no"), mIotMap) Then
                                            Select Case adoIotAlertDataSet.Tables("iot_record_t").Rows(ni)("iot_type")
                                                Case 1 'hcho 
                                                    sIot = "甲醛警告濃度異常,異常濃度:" & adoIotAlertDataSet.Tables("iot_record_t").Rows(ni)("return_value") & ";" 'M0039
                                                Case 2 'co2t
                                                    sIot = "二氧化碳濃度異常,異常濃度:" & adoIotAlertDataSet.Tables("iot_record_t").Rows(ni)("return_value") & ";" 'M0040
                                                Case 3 'pm10
                                                    sIot = "空氣品質PM10異常,異常數值:" & adoIotAlertDataSet.Tables("iot_record_t").Rows(ni)("return_value") & ";"  'M0041
                                                Case 4 'temperature
                                                    sIot = "溫度異常,異常數值:" & adoIotAlertDataSet.Tables("iot_record_t").Rows(ni)("return_value") & "度" & ";" 'M0042
                                                Case 5 'humidity
                                                    sIot = "濕度異常,異常數值:" & adoIotAlertDataSet.Tables("iot_record_t").Rows(ni)("return_value") & "度" & ";" ''M0043
                                            End Select
                                            sIotAlert = sIotAlert & mIotMap.name & ":" & sIot
                                        Else
                                            Select Case adoIotAlertDataSet.Tables("iot_record_t").Rows(ni)("iot_type")
                                                Case 1 'hcho 甲醛
                                                    sIot = "甲醛警告" 'M0039
                                                Case 2 'co2t 
                                                    sIot = "二氧化碳濃度異常,異常濃度:" & adoIotAlertDataSet.Tables("iot_record_t").Rows(ni)("return_value") & ";" 'M0040
                                                Case 3 'pm10
                                                    sIot = "空氣品質PM10異常,異常數值:" & adoIotAlertDataSet.Tables("iot_record_t").Rows(ni)("return_value") & ";" 'M0041
                                                Case 4 'temperature
                                                    sIot = "溫度異常,異常數值:" & adoIotAlertDataSet.Tables("iot_record_t").Rows(ni)("return_value") & "度" & ";" 'M0042
                                                Case 5 'humidity
                                                    sIot = "濕度異常,異常數值:" & adoIotAlertDataSet.Tables("iot_record_t").Rows(ni)("return_value") & "%" & ";" ''M0043
                                            End Select
                                            sIotAlert = sIotAlert & adoIotAlertDataSet.Tables("iot_record_t").Rows(ni)("ip_address") & ":" & sIot
                                        End If
                                    Next
                                    mReturn.returnstatus = 1
                                    mReturn.refreshstatus = 0
                                    mReturn.returndescription = sIotAlert
                                    mReturn.pbxurgentlist = mPbxUrgentlst
                                End If
                                adoIotAlert.Dispose()
                                adoIotAlertDataSet.Dispose()
                                adoIotAlert = Nothing
                                adoIotAlertDataSet = Nothing
                                Call WriteLogFile(smLogFilePath, "[C_01_GetAlertMsg]" & "step2." & "[Set Nothing] :" & "adoIotAlert" & ";" & "adoIotAlertDataSet")
                            Case Else
                                mReturn.returnstatus = 0
                                mReturn.returndescription = "查詢條件錯誤，請輸入查詢條件" 'M1014
                        End Select
                    Else
                        mReturn.returnstatus = 0
                        mReturn.refreshstatus = 0
                        mReturn.returndescription = "資料庫開啟失敗" 'M0002
                    End If
                End If
            End If
            Call WriteLogFile(smLogFilePath, "[C_01_GetAlertMsg]" & "step3." & "[Return String] :" & JsonConvert.SerializeObject(mReturn))
            adoConnection.Close()
            adoConnection.Dispose()
            adoConnection = Nothing
            Call WriteLogFile(smLogFilePath, "[C_01_GetAlertMsg]" & "step4." & ";" & "[CloseDb] :" & "adoConnection")
            Return JsonConvert.SerializeObject(mReturn)

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_01_GetAlertMsg]" & "[Exception] :" & "fncode:" & fncode & ";" & ex.Message)
            mReturn.returnstatus = 0
            mReturn.refreshstatus = 0
            'mReturn.returndescription = "取得弱電告警訊息異常 :" & ex.Message
            mReturn.returndescription = "取得弱電告警訊息異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="媽媽房狀態統計資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_02_GetRoomStatusCnt() As String
        Dim sSql As String 'SQL 語法
        Dim sDate As String = DateTime.Now.ToString("yyyy-MM-dd")
        Dim mRoomStatusCnt As New GetRoomStatusCntModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_02_GetRoomStatusCnt]" & "step1." & "[Input] :" & "NULL:")
            '判斷輸入值
            If String.IsNullOrEmpty(smAreaNmae) Then
                mRoomStatusCnt.returnstatus = 0
                mRoomStatusCnt.returndescription = "查無資料" 'M0005
                Call WriteLogFile(smLogFilePath, "[C_02_GetRoomStatusCnt]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomStatusCnt))
                Return JsonConvert.SerializeObject(mRoomStatusCnt)
            Else
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim mDef As New default_setting_t
                    If GetDefaultSetting(adoConnection, smAreaNmae, mDef) Then
                        sSql = "SELECT lst.code, lst.name,count(*) as cnt FROM room_list_t rlt 
	                            INNER JOIN room_light_setting_t rlst ON ( rlt.no = rlst.room_list_no  )  
	                            INNER JOIN light_setting_t lst ON ( rlst.light_setting_no = lst.no  )
                                WHERE rlst.status=1
                                GROUP BY lst.no, lst.name ORDER BY lst.code "
                        Dim adoStatusCnt As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoStatusCntDataSet As New DataSet
                        Dim nStatusCntCount As Int32
                        adoStatusCnt.Fill(adoStatusCntDataSet, "StatusCnt")
                        nStatusCntCount = adoStatusCntDataSet.Tables("StatusCnt").Rows.Count
                        Dim mListStatusCnt As New List(Of List_RoomStatusCnModel)
                        Dim sStatusName As String = "緊急求救"
                        Dim nStatusCode As Int32 = 99
                        Dim nStatusCnt As Int32 = 0
                        For ni = 0 To nStatusCntCount - 1
                            If adoStatusCntDataSet.Tables("StatusCnt").Rows(ni)("code") < 9 Then
                                mListStatusCnt.Add(New List_RoomStatusCnModel() With {
                                                            .roomstatus_code = adoStatusCntDataSet.Tables("StatusCnt").Rows(ni)("code"),
                                                            .roomstatus_name = adoStatusCntDataSet.Tables("StatusCnt").Rows(ni)("name"),
                                                            .roomstatus_cnt = adoStatusCntDataSet.Tables("StatusCnt").Rows(ni)("cnt")
                                                            })
                            Else
                                nStatusCnt = nStatusCnt + adoStatusCntDataSet.Tables("StatusCnt").Rows(ni)("cnt")
                            End If
                        Next
                        mListStatusCnt.Add(New List_RoomStatusCnModel() With {
                                        .roomstatus_code = nStatusCode,
                                        .roomstatus_name = sStatusName,
                                        .roomstatus_cnt = nStatusCnt
                                        })

                        sSql = "SELECT count(*) as cnt FROM room_list_t"
                        Dim adoRoomCnt As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoRoomCntDataSet As New DataSet
                        adoRoomCnt.Fill(adoRoomCntDataSet, "room_list_t")
                        Dim RoomCntCount As Int32 = adoRoomCntDataSet.Tables("room_list_t").Rows(0)("cnt")

                        sSql = "SELECT lst.code, lst.name,count(*) as cnt FROM room_list_t rlt 
	                            INNER JOIN room_light_setting_t rlst ON ( rlt.no = rlst.room_list_no  )  
	                            INNER JOIN light_setting_t lst ON ( rlst.light_setting_no = lst.no  )
                                WHERE rlst.status=0
                                GROUP BY lst.no, lst.name ORDER BY lst.code "
                        Dim adoStatusOffCnt As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoStatusOffCntDataSet As New DataSet
                        Dim nStatusOffCntCount As Int32
                        adoStatusOffCnt.Fill(adoStatusOffCntDataSet, "StatusCnt")
                        nStatusOffCntCount = adoStatusOffCntDataSet.Tables("StatusCnt").Rows.Count
                        For ni = 0 To nStatusOffCntCount - 1
                            If RoomCntCount = adoStatusOffCntDataSet.Tables("StatusCnt").Rows(ni)("cnt") Then
                                If adoStatusOffCntDataSet.Tables("StatusCnt").Rows(ni)("code") < 9 Then
                                    mListStatusCnt.Add(New List_RoomStatusCnModel() With {
                                                    .roomstatus_code = adoStatusOffCntDataSet.Tables("StatusCnt").Rows(ni)("code"),
                                                    .roomstatus_name = adoStatusOffCntDataSet.Tables("StatusCnt").Rows(ni)("name"),
                                                    .roomstatus_cnt = 0
                                                    })
                                End If
                            End If
                        Next
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomStatusCnt.returnstatus = 1
                        mRoomStatusCnt.returndescription = "成功"
                        mRoomStatusCnt.RoomStatusCnt = mListStatusCnt
                        Call WriteLogFile(smLogFilePath, "[C_02_GetRoomStatusCnt]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomStatusCnt))
                        Return JsonConvert.SerializeObject(mRoomStatusCnt)
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomStatusCnt.returnstatus = 0
                        mRoomStatusCnt.returndescription = "查無資料" 'M0005
                        Call WriteLogFile(smLogFilePath, "[C_02_GetRoomStatusCnt]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomStatusCnt))
                        Return JsonConvert.SerializeObject(mRoomStatusCnt)
                    End If
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mRoomStatusCnt.returnstatus = 0
                    mRoomStatusCnt.returndescription = "開啟資料庫失敗" 'M0002
                    Call WriteLogFile(smLogFilePath, "[C_02_GetRoomStatusCnt]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomStatusCnt))
                    Return JsonConvert.SerializeObject(mRoomStatusCnt)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_02_GetRoomStatusCnt]" & "[Exception] :" & "NULL:" & ";" & ex.Message)
            mRoomStatusCnt.returnstatus = 0
            'mRoomStatusCnt.returndescription = "媽媽房狀態統計異常 : " & ex.Message
            mRoomStatusCnt.returndescription = "媽媽房狀態統計異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mRoomStatusCnt)
        End Try
    End Function
    <WebMethod(Description:="取得九宮格房務資訊")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_03_GetRoomList(roomstatus_code As Int32) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mRoomList As New GetRoomListModel
        Dim sDateStart As String = DateTime.Now.AddDays(1).ToString("yyyy-MM-dd")
        Dim sDateEnd As String = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_03_GetRoomList]" & "step1." & "[Input] :" & "roomstatus_code:" & roomstatus_code)
            '判斷輸入值
            If String.IsNullOrEmpty(roomstatus_code) Then
                mRoomList.returnstatus = 0
                mRoomList.returndescription = "房間狀態錯誤(房門燈號)，請設定一個房間狀態(房門燈號)" 'M1026
                Call WriteLogFile(smLogFilePath, "[C_03_GetRoomList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomList))
                Return JsonConvert.SerializeObject(mRoomList)
            End If
            If roomstatus_code < 0 Then
                mRoomList.returnstatus = 0
                mRoomList.returndescription = "房間狀態錯誤(房門燈號)，請設定一個房間狀態(房門燈號)" 'M1026
                Call WriteLogFile(smLogFilePath, "[C_03_GetRoomList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomList))
                Return JsonConvert.SerializeObject(mRoomList)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '取得房間狀態列表
                If roomstatus_code = 0 Then
                    sSql = "SELECT no,room_no FROM room_list_t ORDER BY room_no"
                Else
                    If roomstatus_code = 99 Then
                        sSql = "SELECT rlt.no,rlt.room_no
                            FROM room_list_t rlt INNER JOIN room_light_setting_t rlst ON ( rlt.no = rlst.room_list_no  ) 
                            INNER JOIN light_setting_t lst ON ( rlst.light_setting_no = lst.no  ) 
                            WHERE lst.code in (9,10,11) AND rlst.status=1 GROUP BY rlt.no,rlt.room_no ORDER BY rlt.room_no"
                    Else
                        sSql = "SELECT rlt.no,rlt.room_no
                            FROM room_list_t rlt INNER JOIN room_light_setting_t rlst ON ( rlt.no = rlst.room_list_no  ) 
                            INNER JOIN light_setting_t lst ON ( rlst.light_setting_no = lst.no  ) 
                            WHERE lst.code=" & roomstatus_code & " AND rlst.status=1 ORDER BY rlt.room_no"
                    End If
                End If
                Dim adoRoom As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoRoomDataSet As New DataSet
                Dim nRoomCount As Int32
                Dim mListRoom As New List(Of RoomlistDataModel)
                adoRoom.Fill(adoRoomDataSet, "room_list_t")
                nRoomCount = adoRoomDataSet.Tables("room_list_t").Rows.Count

                For ni = 0 To nRoomCount - 1
                    '取得入住資訊
                    sSql = "SELECT * FROM customer_mama_t WHERE room_list_no=" & adoRoomDataSet.Tables("room_list_t").Rows(ni)("no") &
                           " AND check_in_t<='" & sDateStart & "' AND check_out_t>='" & sDateEnd & "'   ORDER BY check_in_t"
                    Dim adoCustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoCustomerDataSet As New DataSet
                    Dim nCustomerCount As Int32
                    adoCustomer.Fill(adoCustomerDataSet, "customer_mama_t")
                    nCustomerCount = adoCustomerDataSet.Tables("customer_mama_t").Rows.Count
                    Dim dCheckIn As DateTime
                    Dim dCheckOut As DateTime
                    Dim mCustomer As New List(Of CustomerlistModel)
                    Dim mLight As New List(Of Room_Light_SettingModel)
                    Dim nLightCount As Int32 = 0
                    Dim bWrite99 As Boolean = True
                    For nj = 0 To nCustomerCount - 1
                        '取得燈號資訊
                        sSql = "SELECT lst.code,lst.name,rlst.status
                                FROM room_light_setting_t rlst 
                                INNER JOIN light_setting_t lst ON ( rlst.light_setting_no = lst.no  )  
                                WHERE (lst.code in(3,4,6,7) OR lst.light_type=3) AND rlst.room_list_no=" & adoRoomDataSet.Tables("room_list_t").Rows(ni)("no") & " ORDER BY lst.code"
                        Dim adoLight As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoLightDataSet As New DataSet
                        adoLight.Fill(adoLightDataSet, "room_light_setting_t")
                        nLightCount = adoLightDataSet.Tables("room_light_setting_t").Rows.Count
                        For nk = 0 To nLightCount - 1
                            If adoLightDataSet.Tables("room_light_setting_t").Rows(nk)("code") < 9 Then
                                '取得燈號狀態資訊
                                mLight.Add(New Room_Light_SettingModel() With {
                                      .roomstatus_code = adoLightDataSet.Tables("room_light_setting_t").Rows(nk)("code"),
                                      .roomstatus_name = adoLightDataSet.Tables("room_light_setting_t").Rows(nk)("name"),
                                      .light_status = adoLightDataSet.Tables("room_light_setting_t").Rows(nk)("status")
                                     })
                            Else
                                If bWrite99 Then
                                    mLight.Add(New Room_Light_SettingModel() With {
                                            .roomstatus_code = 99,
                                            .roomstatus_name = "緊急求救",
                                            .light_status = adoLightDataSet.Tables("room_light_setting_t").Rows(nk)("status")
                                            })
                                    bWrite99 = False
                                End If
                            End If
                        Next
                        '寫入住房資料
                        dCheckIn = adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("check_in_t")
                        dCheckOut = adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("check_out_t")
                        Dim mMamaRoom As New room_list_t
                        Call GetRoom(adoConnection, adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("room_list_no"), mMamaRoom)
                        mCustomer.Add(New CustomerlistModel() With {
                                  .mama_id = adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("id_card_no"),
                                  .mama_name = adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("name"),
                                  .check_in_t = dCheckIn.ToString("yyyy-MM-dd HH:mm:ss"),
                                  .check_out_t = dCheckOut.ToString("yyyy-MM-dd HH:mm:ss"),
                                  .stay_in_a_hotel = adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("stay_in_a_hotel")
                                   })
                    Next
                    '取得待入住資訊
                    sSql = "SELECT * FROM customer_mama_t WHERE room_list_no=" & adoRoomDataSet.Tables("room_list_t").Rows(ni)("no") &
                           " AND check_in_t>='" & sDateStart & "' ORDER BY check_in_t"
                    Dim adoCustomerA As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoCustomerADataSet As New DataSet
                    Dim nCustomerACount As Int32
                    adoCustomerA.Fill(adoCustomerADataSet, "customer_mama_t")
                    nCustomerACount = adoCustomerADataSet.Tables("customer_mama_t").Rows.Count
                    Dim nLightACount As Int32 = 0
                    Dim bWriteLight As Boolean = True
                    Dim bWrite As Boolean = True
                    For nj = 0 To nCustomerACount - 1
                        If nLightCount = 0 Then
                            '取得燈號資訊
                            sSql = "SELECT lst.code,lst.name,rlst.status
                                FROM room_light_setting_t rlst 
                                INNER JOIN light_setting_t lst ON ( rlst.light_setting_no = lst.no  )  
                                WHERE (lst.code in(3,4,6,7) OR lst.light_type=3) AND rlst.room_list_no=" & adoRoomDataSet.Tables("room_list_t").Rows(ni)("no") & " ORDER BY lst.code"
                            Dim adoLightA As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoLightADataSet As New DataSet
                            adoLightA.Fill(adoLightADataSet, "room_light_setting_t")
                            nLightACount = adoLightADataSet.Tables("room_light_setting_t").Rows.Count
                            For nk = 0 To nLightACount - 1
                                If adoLightADataSet.Tables("room_light_setting_t").Rows(nk)("code") < 9 And bWriteLight = True Then
                                    '取得燈號狀態資訊
                                    mLight.Add(New Room_Light_SettingModel() With {
                                          .roomstatus_code = adoLightADataSet.Tables("room_light_setting_t").Rows(nk)("code"),
                                          .roomstatus_name = adoLightADataSet.Tables("room_light_setting_t").Rows(nk)("name"),
                                          .light_status = adoLightADataSet.Tables("room_light_setting_t").Rows(nk)("status")
                                         })
                                Else
                                    If bWrite Then
                                        mLight.Add(New Room_Light_SettingModel() With {
                                                .roomstatus_code = 99,
                                                .roomstatus_name = "緊急求救",
                                                .light_status = adoLightADataSet.Tables("room_light_setting_t").Rows(nk)("status")
                                                })
                                        bWrite = False
                                    End If
                                End If
                            Next
                            bWriteLight = False
                        End If
                        '寫入住房資料
                        dCheckIn = adoCustomerADataSet.Tables("customer_mama_t").Rows(nj)("check_in_t")
                        dCheckOut = adoCustomerADataSet.Tables("customer_mama_t").Rows(nj)("check_out_t")
                        Dim mMamaRoomA As New room_list_t
                        Call GetRoom(adoConnection, adoCustomerADataSet.Tables("customer_mama_t").Rows(nj)("room_list_no"), mMamaRoomA)
                        mCustomer.Add(New CustomerlistModel() With {
                                  .mama_id = adoCustomerADataSet.Tables("customer_mama_t").Rows(nj)("id_card_no"),
                                  .mama_name = adoCustomerADataSet.Tables("customer_mama_t").Rows(nj)("name"),
                                  .check_in_t = dCheckIn.ToString("yyyy-MM-dd HH:mm:ss"),
                                  .check_out_t = dCheckOut.ToString("yyyy-MM-dd HH:mm:ss"),
                                  .stay_in_a_hotel = adoCustomerADataSet.Tables("customer_mama_t").Rows(nj)("stay_in_a_hotel")
                                   })
                    Next
                    '寫入空房資訊
                    If nLightCount = 0 And nLightACount = 0 Then
                        sSql = "SELECT lst.code,lst.name,rlst.status
                                FROM room_light_setting_t rlst 
                                INNER JOIN light_setting_t lst ON ( rlst.light_setting_no = lst.no  )  
                                WHERE (lst.code in(3,4,6,7) OR lst.light_type=3) AND rlst.room_list_no=" & adoRoomDataSet.Tables("room_list_t").Rows(ni)("no") & " ORDER BY lst.code"
                        Dim adoNotLight As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoNotLightDataSet As New DataSet
                        Dim nNotLightCount As Int32
                        adoNotLight.Fill(adoNotLightDataSet, "room_light_setting_t")
                        nNotLightCount = adoNotLightDataSet.Tables("room_light_setting_t").Rows.Count
                        Dim bWriteE As Boolean = True
                        For nk = 0 To nNotLightCount - 1
                            '取得燈號狀態資訊
                            If adoNotLightDataSet.Tables("room_light_setting_t").Rows(nk)("code") < 9 Then
                                '取得燈號狀態資訊
                                mLight.Add(New Room_Light_SettingModel() With {
                                      .roomstatus_code = adoNotLightDataSet.Tables("room_light_setting_t").Rows(nk)("code"),
                                      .roomstatus_name = adoNotLightDataSet.Tables("room_light_setting_t").Rows(nk)("name"),
                                      .light_status = adoNotLightDataSet.Tables("room_light_setting_t").Rows(nk)("status")
                                     })
                            Else
                                If bWriteE Then
                                    mLight.Add(New Room_Light_SettingModel() With {
                                            .roomstatus_code = 99,
                                            .roomstatus_name = "緊急求救",
                                            .light_status = adoNotLightDataSet.Tables("room_light_setting_t").Rows(nk)("status")
                                            })
                                    bWriteE = False
                                End If
                            End If
                        Next
                    End If
                    mCustomer.Add(New CustomerlistModel() With {
                                  .mama_id = " ",
                                  .mama_name = " ",
                                  .check_in_t = " ",
                                  .check_out_t = " ",
                                  .stay_in_a_hotel = 0
                                   })
                    mListRoom.Add(New RoomlistDataModel() With {
                                  .room_no = adoRoomDataSet.Tables("room_list_t").Rows(ni)("room_no"),
                                  .customerlist = mCustomer,
                                  .room_light_setting = mLight
                                   })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mRoomList.returnstatus = 1
                mRoomList.returndescription = "成功"
                mRoomList.room_list = mListRoom
                Call WriteLogFile(smLogFilePath, "[C_03_GetRoomList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomList))
                Return JsonConvert.SerializeObject(mRoomList)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mRoomList.returnstatus = 0
                mRoomList.returndescription = "開啟資料庫失敗" 'M0002
                Call WriteLogFile(smLogFilePath, "[C_03_GetRoomList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomList))
                Return JsonConvert.SerializeObject(mRoomList)
            End If


        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_03_GetRoomList]" & "[Exception] :" & "roomstatus_code:" & roomstatus_code & ";" & ex.Message)
            mRoomList.returnstatus = 0
            'mRoomList.returndescription = "取得九宮格房務資訊異常 :" & ex.Message
            mRoomList.returndescription = "取得九宮格房務資訊異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mRoomList)
        End Try
    End Function
    <WebMethod(Description:="取得媽媽房間備註")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_04_GetDescRoom(room_no As String, mama_id As String, mama_name As String, start_datetime As String, end_datetime As String) As String
        Dim sSql As String = "" 'SQL 語法
        Dim sSqlWhere As String = "" 'SQL 條件 語法
        Dim sSqlLightWhere As String = ""
        Dim mGetDescRoom As New GetRoomDescModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_04_GetDescRoom]" & "step1." & "[Input] :" & "room_no:" & room_no & ";" & "mama_name:" & mama_name & ";" & "start_datetime:" & start_datetime & ";" & "end_datetime:" & end_datetime)
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                If String.IsNullOrEmpty(room_no) Or room_no = "ALL" Then
                    sSqlWhere = sSqlWhere & ""
                Else
                    Dim mRoom As New room_list_t
                    If GetRoom(adoConnection, room_no, mRoom) Then
                        sSqlWhere = sSqlWhere & " AND room_list_no=" & mRoom.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mGetDescRoom.returnstatus = 0
                        mGetDescRoom.returndescription = room_no & "查無資料" 'M0005
                        Call WriteLogFile(smLogFilePath, "[C_04_GetDescRoom]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetDescRoom))
                        Return JsonConvert.SerializeObject(mGetDescRoom)
                    End If
                End If
                If String.IsNullOrEmpty(mama_id) = False Then
                    sSqlWhere = sSqlWhere & " AND id_card_no='" & mama_id & "'"
                End If
                If String.IsNullOrEmpty(mama_name) = False Then
                    sSqlWhere = sSqlWhere & " AND name like '%" & mama_name & "%'"
                End If
                If String.IsNullOrEmpty(start_datetime) = False Then
                    sSqlWhere = sSqlWhere & " AND dcmt.created_t>='" & start_datetime & "'"
                    sSqlLightWhere = sSqlLightWhere & " AND created_t>='" & start_datetime & "'"
                End If
                If String.IsNullOrEmpty(end_datetime) = False Then
                    end_datetime = Convert.ToDateTime(end_datetime).AddDays(1).ToString
                    sSqlWhere = sSqlWhere & " AND dcmt.created_t<='" & end_datetime & "'"
                    sSqlLightWhere = sSqlLightWhere & " AND created_t<='" & end_datetime & "'"
                End If
                sSql = "SELECT dcmt.customer_mama_no, dcmt.description, dcmt.created_t, dcmt.employee_num,cmt.id_card_no,cmt.name
                    FROM customer_mama_t cmt 
                 INNER JOIN desc_customer_mama_t dcmt ON ( cmt.no = dcmt.customer_mama_no  )  WHERE 0=0 "
                sSql = sSql & sSqlWhere
                Dim adoList As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoListDataSet As New DataSet
                Dim nListCount As Int32
                adoList.Fill(adoListDataSet, "DescList")
                nListCount = adoListDataSet.Tables("DescList").Rows.Count
                Dim mDescRooomList As New List(Of List_Desc_RoomModel)
                '取出房間備註
                Dim mNewEmp As New employee_t
                Dim bFlagTemp As Boolean
                Dim dCreated As DateTime
                For ni = 0 To nListCount - 1
                    dCreated = adoListDataSet.Tables("DescList").Rows(ni)("created_t")
                    bFlagTemp = GetEmployeeData(adoConnection, adoListDataSet.Tables("DescList").Rows(ni)("employee_num"), mNewEmp)
                    mDescRooomList.Add(New List_Desc_RoomModel() With {
                                    .employee_num = adoListDataSet.Tables("DescList").Rows(ni)("employee_num"),
                                    .employee_name = mNewEmp.name,
                                    .created_t = dCreated.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .description = adoListDataSet.Tables("DescList").Rows(ni)("id_card_no") & "," & adoListDataSet.Tables("DescList").Rows(ni)("name") & "," & adoListDataSet.Tables("DescList").Rows(ni)("description")
                                    })
                Next
                sSql = "SELECT * FROM desc_room_light_setting_t WHERE 0=0 "
                sSql = sSql & sSqlLightWhere
                Dim adoListLightSet As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoListLightSetDataSet As New DataSet
                Dim nListLightSetCount As Int32
                adoListLightSet.Fill(adoListLightSetDataSet, "desc_room_light_setting_t")
                nListLightSetCount = adoListLightSetDataSet.Tables("desc_room_light_setting_t").Rows.Count
                For ni = 0 To nListLightSetCount - 1
                    dCreated = adoListLightSetDataSet.Tables("desc_room_light_setting_t").Rows(ni)("created_t")
                    bFlagTemp = GetEmployeeData(adoConnection, adoListLightSetDataSet.Tables("desc_room_light_setting_t").Rows(ni)("employee_num"), mNewEmp)
                    mDescRooomList.Add(New List_Desc_RoomModel() With {
                                    .employee_num = adoListLightSetDataSet.Tables("desc_room_light_setting_t").Rows(ni)("employee_num"),
                                    .employee_name = mNewEmp.name,
                                    .created_t = dCreated.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .description = adoListLightSetDataSet.Tables("desc_room_light_setting_t").Rows(ni)("description")
                                    })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetDescRoom.returnstatus = 1
                mGetDescRoom.returndescription = "成功"
                mGetDescRoom.descroomlist = mDescRooomList
                Call WriteLogFile(smLogFilePath, "[C_04_GetDescRoom]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetDescRoom))
                Return JsonConvert.SerializeObject(mGetDescRoom)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetDescRoom.returnstatus = 0
                mGetDescRoom.returndescription = "開啟資料庫失敗" 'M0002
                Call WriteLogFile(smLogFilePath, "[C_04_GetDescRoom]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetDescRoom))
                Return JsonConvert.SerializeObject(mGetDescRoom)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_04_GetDescRoom]" & "[Exception] :" & "room_no:" & room_no & ";" & "mama_name:" & mama_name & ";" & "start_datetime:" & start_datetime & ";" & "end_datetime:" & end_datetime & ";" & ex.Message)
            mGetDescRoom.returnstatus = 0
            'mGetDescRoom.returndescription = "取得媽媽房間備註異常 :" & ex.Message
            mGetDescRoom.returndescription = "取得媽媽房間備註異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetDescRoom)
        End Try


    End Function
    <WebMethod(Description:="取得房間燈號資訊")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_05_GetRoomLight(room_no As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mRoomLight As New GetRoomLightModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_05_GetRoomLight]" & "step1." & "[Input] :" & "room_no:" & room_no)
            If String.IsNullOrEmpty(room_no) Then
                mRoomLight.returnstatus = 0
                mRoomLight.returndescription = "查詢條件錯誤，請輸入查詢條件" 'M1014
                Call WriteLogFile(smLogFilePath, "[C_05_GetRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                Return JsonConvert.SerializeObject(mRoomLight)
            Else
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    '取得房間編號
                    Dim mRoom As New room_list_t
                    If GetRoom(adoConnection, room_no, mRoom) Then
                        sSql = "SELECT * FROM room_light_setting_t WHERE room_list_no=" & mRoom.no
                        Dim adoRoomLight As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoRoomLightDataSet As New DataSet
                        Dim nRoomLightCount As Int32
                        adoRoomLight.Fill(adoRoomLightDataSet, "room_light_setting_t")
                        nRoomLightCount = adoRoomLightDataSet.Tables("room_light_setting_t").Rows.Count
                        Dim mRoomlightlist As New List(Of roomlightlistModel)
                        For ni = 0 To nRoomLightCount - 1
                            '取得燈號狀態資訊
                            Dim mLightSet As New light_setting_t
                            Dim bFalgLight As Boolean
                            bFalgLight = GetLightSetting(adoConnection, adoRoomLightDataSet.Tables("room_light_setting_t").Rows(ni)("light_setting_no"), mLightSet)
                            '寫入回傳資料
                            Dim mEmp As New employee_t
                            Dim mMama As New customer_mama_t
                            Dim bFlag As Boolean
                            bFlag = GetEmployeeData(adoConnection, adoRoomLightDataSet.Tables("room_light_setting_t").Rows(ni)("employee_num"), mEmp)
                            'bFlag = GetCustomerMama(adoRoomLightDataSet.Tables("room_light_setting_t").Rows(ni)("customer_mama_no"), mMama)
                            mRoomlightlist.Add(New roomlightlistModel() With {
                                .room_no = mRoom.room_no,
                                .light_type = mLightSet.light_type,
                                .roomstatus_code = mLightSet.code,
                                .roomstatus_name = mLightSet.name,
                                .light_status = adoRoomLightDataSet.Tables("room_light_setting_t").Rows(ni)("status")
                                })
                        Next
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomLight.returnstatus = 1
                        mRoomLight.returndescription = "成功"
                        mRoomLight.roomlightlist = mRoomlightlist
                        Call WriteLogFile(smLogFilePath, "[C_05_GetRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                        Return JsonConvert.SerializeObject(mRoomLight)
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomLight.returnstatus = 0
                        mRoomLight.returndescription = "查無資料" 'M0005
                        Call WriteLogFile(smLogFilePath, "[C_05_GetRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                        Return JsonConvert.SerializeObject(mRoomLight)
                    End If
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mRoomLight.returnstatus = 0
                    mRoomLight.returndescription = "開啟資料庫失敗" 'M0002
                    Call WriteLogFile(smLogFilePath, "[C_05_GetRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                    Return JsonConvert.SerializeObject(mRoomLight)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_05_GetRoomLight]" & "[Exception] :" & "room_no:" & room_no & ";" & ex.Message)
            mRoomLight.returnstatus = 0
            'mRoomLight.returndescription = "取得房間燈號資訊異常 :" & ex.Message
            mRoomLight.returndescription = "取得房間燈號資訊異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mRoomLight)
        End Try
    End Function
    <WebMethod(Description:="編輯房間燈號資訊")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_06_SetRoomLight(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim sSql As String
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_06_SetRoomLight]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料" 'M1015
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                '判斷欄位合理性
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式" 'M1017
                ElseIf String.IsNullOrEmpty(objJoson("room_no")) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼" 'M1035
                ElseIf String.IsNullOrEmpty(objJoson("employee_number")) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號" 'M0014
                Else
                    '取得編輯資料
                    Dim mSetRoomLight As New SetRoomLightModel
                    mSetRoomLight.operatemode = objJoson("operatemode")
                    mSetRoomLight.room_no = objJoson("room_no")
                    mSetRoomLight.employee_number = objJoson("employee_number")
                    mSetRoomLight.description = objJoson("description")
                    mSetRoomLight.roomlightset = JsonConvert.DeserializeObject(Of List(Of RoomlightsetModel))(objJoson("roomlightset").ToString)
                    adoConnection.ConnectionString = DbConString(smDbIP)
                    adoConnection.Open()
                    If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                        '取得員工資料
                        Dim mEmp As New employee_t
                        If GetEmployeeData(adoConnection, mSetRoomLight.employee_number, "", mEmp) = False Then
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "查無操作員工工號" 'M0014
                        Else
                            '取得房間設定資料
                            Dim mRoomSet As New room_list_t
                            If GetRoom(adoConnection, mSetRoomLight.room_no, mRoomSet) = False Then
                                mReturn.returnstatus = 0
                                mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼" 'M1035
                            Else
                                '編輯房間燈號狀態
                                Dim mLightSet As New light_setting_t
                                Dim nLightCnt As Int32 = 0
                                Dim bCheck As Boolean = True
                                For ni = 0 To mSetRoomLight.roomlightset.Count - 1
                                    If GetLightSettingByCode(adoConnection, mSetRoomLight.roomlightset(ni).roomstatus_code, mLightSet) Then
                                        If mLightSet.light_type = 1 Then
                                            nLightCnt = nLightCnt + 1
                                        End If
                                    Else
                                        mReturn.returnstatus = 0
                                        mReturn.returndescription = "查無燈號狀態" 'M0045
                                        bCheck = False
                                    End If
                                Next
                                If bCheck Then
                                    If nLightCnt > 1 Then
                                        mReturn.returnstatus = 0
                                        mReturn.returndescription = "房間狀態錯誤(房門燈號)，請設定一個房間狀態(房門燈號)" 'M1026
                                    ElseIf nLightCnt < 1 Then
                                        mReturn.returnstatus = 0
                                        mReturn.returndescription = "房間狀態錯誤(房門燈號)，請設定一個房間狀態(房門燈號)" 'M1026
                                    Else
                                        '將要room_light_setting_t修正的房間先設為OFF
                                        Dim sUpdateSql As String = ""
                                        Dim adoTraUpateCommand As New MySqlConnector.MySqlCommand
                                        adoTraUpateCommand.Connection = adoConnection
                                        adoTraUpateCommand.CommandTimeout = 0
                                        If mSetRoomLight.roomlightset.Count > 0 Then
                                            sUpdateSql = "UPDATE room_light_setting_t SET status=0 WHERE room_list_no =" & mRoomSet.no
                                            adoTraUpateCommand.CommandText = sUpdateSql
                                            adoTraUpateCommand.ExecuteNonQuery()
                                        End If
                                        adoTraUpateCommand.Dispose()
                                        adoTraUpateCommand = Nothing
                                        Call WriteLogFile(smLogFilePath, "[C_06_SetRoomLight]" & "step2." & "[UpateCommand Set Nothing] :" & "adoTraUpateCommand")
                                        'APP 緊急求救 OFF
                                        Dim mPbxMap_off As New pbx_map_t
                                        If GetPbxMapByRoomNo(adoConnection, mRoomSet.no, mPbxMap_off) Then
                                            sSql = "SELECT * FROM pbx_urgent_t WHERE ext_num='" & mPbxMap_off.ext_num.Trim & "' AND closed_t='1911-01-01 00:00:00' AND (event_status=1 OR alarm_status=1) "
                                            Dim adoDaAccOff As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                            Dim adoDsAccOff As New DataSet
                                            Dim adoDataRowAccOff As DataRow
                                            Dim dTempOff As DateTime = DateTime.Now
                                            Dim adoCbAccOff As New MySqlConnector.MySqlCommandBuilder(adoDaAccOff)
                                            adoDaAccOff.Fill(adoDsAccOff, "AccOff")
                                            Dim nPbxCnt As Long = adoDsAccOff.Tables("AccOff").Rows.Count
                                            For ni = 0 To nPbxCnt - 1
                                                adoDaAccOff.UpdateCommand = adoCbAccOff.GetUpdateCommand()
                                                adoDataRowAccOff = adoDsAccOff.Tables("AccOff").Rows(ni)
                                                adoDataRowAccOff("event_status") = 0
                                                adoDataRowAccOff("alarm_status") = 0
                                                adoDataRowAccOff("closed_t") = dTempOff.ToString("yyyy-MM-dd HH:mm:ss")
                                                adoDaAccOff.Update(adoDsAccOff.Tables("AccOff"))
                                                adoDsAccOff.Tables("AccOff").AcceptChanges()
                                                '新增APP緊急求救備註
                                                sSql = "SELECT * FROM desc_pbx_urgent_t WHERE no = 0"
                                                Dim adoDapbxDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                                Dim adoDspbxDesc As New DataSet
                                                Dim adoDataRowpbxDesc As DataRow
                                                Dim adoCbpbxDesc As New MySqlConnector.MySqlCommandBuilder(adoDapbxDesc)
                                                adoDapbxDesc.Fill(adoDspbxDesc, "desc_pbx_urgent_t")
                                                adoDapbxDesc.InsertCommand = adoCbpbxDesc.GetInsertCommand()
                                                adoDataRowpbxDesc = adoDspbxDesc.Tables("desc_pbx_urgent_t").NewRow
                                                adoDataRowpbxDesc("description") = mSetRoomLight.room_no & "APP 緊急求救 OFF;" & "分機:" & mPbxMap_off.ext_num
                                                adoDataRowpbxDesc("created_t") = dTempOff.ToString("yyyy-MM-dd HH:mm:ss")
                                                adoDataRowpbxDesc("employee_num") = mEmp.no
                                                adoDataRowpbxDesc("pbx_urgent_no") = adoDataRowAccOff("no")
                                                adoDspbxDesc.Tables("desc_pbx_urgent_t").Rows.Add(adoDataRowpbxDesc)
                                                adoDapbxDesc.Update(adoDspbxDesc.Tables("desc_pbx_urgent_t"))
                                                adoDspbxDesc.Tables("desc_pbx_urgent_t").AcceptChanges()
                                                adoDapbxDesc.Dispose()
                                                adoDspbxDesc.Dispose()
                                                adoCbpbxDesc.Dispose()
                                                adoDapbxDesc = Nothing
                                                adoDspbxDesc = Nothing
                                                adoCbpbxDesc = Nothing
                                                Call WriteLogFile(smLogFilePath, "[C_06_SetRoomLight]" & "step2." & "[APP 緊急求救OFF備註 Set Nothing] :" & "adoDapbxDesc" & ";" & "adoDspbxDesc" & ";" & "adoCbpbxDesc")
                                            Next
                                            adoDaAccOff.Dispose()
                                            adoDsAccOff.Dispose()
                                            adoCbAccOff.Dispose()
                                            adoDaAccOff = Nothing
                                            adoDsAccOff = Nothing
                                            adoCbAccOff = Nothing
                                            Call WriteLogFile(smLogFilePath, "[C_06_SetRoomLight]" & "step2." & "[APP 緊急求救 OFF Set Nothing] :" & "adoDaAccOff" & ";" & "adoDsAccOff" & ";" & "adoCbAccOff")
                                        End If
                                        '房燈設定
                                        Dim sReturn As String = ""
                                        For ni = 0 To mSetRoomLight.roomlightset.Count - 1
                                            Call GetLightSettingByCode(adoConnection, mSetRoomLight.roomlightset(ni).roomstatus_code, mLightSet)
                                            sSql = "SELECT * FROM room_light_setting_t WHERE light_setting_no =" & mLightSet.no & " AND room_list_no=" & mRoomSet.no
                                            Dim adoDaRoomLight As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                            Dim adoDsRoomLight As New DataSet
                                            Dim adoDataRowRoomLight As DataRow
                                            Dim adoCbRoomLight As New MySqlConnector.MySqlCommandBuilder(adoDaRoomLight)
                                            adoDaRoomLight.Fill(adoDsRoomLight, "room_light_setting_t")
                                            Dim nRoomLightCnt As Long = adoDsRoomLight.Tables("room_light_setting_t").Rows.Count
                                            '房號燈設定呼叫前端
                                            If mSetRoomLight.roomlightset(ni).status = 1 And mLightSet.light_type = 1 Then 'ON
                                                Call wsWeakControl.A01_SetDoorlight(adoDsRoomLight.Tables("room_light_setting_t").Rows(0)("ip_address"), mLightSet.r, mLightSet.g, mLightSet.b, 50)
                                                If smForeignMode <> "DEV" Then
                                                    Select Case mLightSet.no
                                                        Case 1
                                                            Call SetLightStatus(smForeignUrl, mSetRoomLight.room_no, "02", sReturn)
                                                        Case 2
                                                            Call SetLightStatus(smForeignUrl, mSetRoomLight.room_no, "01", sReturn)
                                                        Case 3
                                                            Call SetLightStatus(smForeignUrl, mSetRoomLight.room_no, "03", sReturn)
                                                        Case 4
                                                            Call SetLightStatus(smForeignUrl, mSetRoomLight.room_no, "04", sReturn)
                                                        Case 7
                                                            Call SetLightStatus(smForeignUrl, mSetRoomLight.room_no, "05", sReturn)
                                                    End Select
                                                End If

                                            End If
                                            Call WriteLogFile(smLogFilePath, "[C_06_SetRoomLight]" & "step2." & "[呼叫前端房號燈設定] :" & "roomlightset.status :" & mSetRoomLight.roomlightset(ni).status & ";" & mSetRoomLight.room_no & mLightSet.name & "燈號設定,前端回傳LOG :" & sReturn)
                                            '資料編輯
                                            adoDaRoomLight.UpdateCommand = adoCbRoomLight.GetUpdateCommand
                                            adoDataRowRoomLight = adoDsRoomLight.Tables("room_light_setting_t").Rows(0)
                                            adoDataRowRoomLight("status") = mSetRoomLight.roomlightset(ni).status
                                            adoDataRowRoomLight("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                                            adoDataRowRoomLight("employee_num") = mEmp.no
                                            adoDaRoomLight.Update(adoDsRoomLight.Tables("room_light_setting_t"))
                                            adoDsRoomLight.Tables("room_light_setting_t").AcceptChanges()
                                            adoDaRoomLight.Dispose()
                                            adoDsRoomLight.Dispose()
                                            adoCbRoomLight.Dispose()
                                            adoDaRoomLight = Nothing
                                            adoDsRoomLight = Nothing
                                            adoCbRoomLight = Nothing
                                            Call WriteLogFile(smLogFilePath, "[C_06_SetRoomLight]" & "step3." & "[房號燈設定 Set Nothing] :" & "adoDaRoomLight" & ";" & "adoDsRoomLight" & ";" & "adoCbRoomLight")
                                            ' APP 緊急求救 ON
                                            If mSetRoomLight.roomlightset(ni).roomstatus_code = 9 Then
                                                Dim mPbxMap As New pbx_map_t
                                                If GetPbxMapByRoomNo(adoConnection, mRoomSet.no, mPbxMap) Then
                                                    sSql = "SELECT * FROM pbx_urgent_t WHERE no=0"
                                                    Dim adoDaAcc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                                    Dim adoDsAcc As New DataSet
                                                    Dim adoDataRowAcc As DataRow
                                                    Dim dTemp As DateTime = DateTime.Now
                                                    Dim adoCbAcc As New MySqlConnector.MySqlCommandBuilder(adoDaAcc)
                                                    adoDaAcc.Fill(adoDsAcc, "Acc")
                                                    adoDaAcc.InsertCommand = adoCbAcc.GetInsertCommand()
                                                    adoDataRowAcc = adoDsAcc.Tables("Acc").NewRow
                                                    adoDataRowAcc("ext_num") = mPbxMap.ext_num
                                                    adoDataRowAcc("ip_address") = mPbxMap.ip_address
                                                    adoDataRowAcc("event_status") = 1
                                                    adoDataRowAcc("alarm_status") = 1
                                                    adoDataRowAcc("created_t") = dTemp.ToString("yyyy-MM-dd HH:mm:ss")
                                                    adoDataRowAcc("closed_t") = "1911-01-01"
                                                    adoDsAcc.Tables("Acc").Rows.Add(adoDataRowAcc)
                                                    adoDaAcc.Update(adoDsAcc.Tables("Acc"))
                                                    adoDsAcc.Tables("Acc").AcceptChanges()
                                                End If
                                                Call WriteLogFile(smLogFilePath, "[C_06_SetRoomLight]" & "step3." & "[APP 緊急求救 ON Set Nothing] :" & "adoDaRoomLight" & ";" & "adoDsRoomLight" & ";" & "adoCbRoomLight")
                                            End If
                                            '新增備註資料
                                            sSql = "SELECT * FROM desc_room_light_setting_t WHERE no = 0"
                                            Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                            Dim adoDsDesc As New DataSet
                                            Dim adoDataRowDesc As DataRow
                                            Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                                            adoDaDesc.Fill(adoDsDesc, "desc_room_light_setting_t")
                                            adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                                            adoDataRowDesc = adoDsDesc.Tables("desc_room_light_setting_t").NewRow
                                            adoDataRowDesc("description") = mSetRoomLight.description & ";" & mSetRoomLight.room_no & mLightSet.name & "燈號設定,前端回傳LOG:" & sReturn
                                            adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                                            adoDataRowDesc("employee_num") = mEmp.no
                                            adoDataRowDesc("room_light_setting_no") = mLightSet.no
                                            adoDsDesc.Tables("desc_room_light_setting_t").Rows.Add(adoDataRowDesc)
                                            adoDaDesc.Update(adoDsDesc.Tables("desc_room_light_setting_t"))
                                            adoDsDesc.Tables("desc_room_light_setting_t").AcceptChanges()
                                            adoDaDesc.Dispose()
                                            adoDsDesc.Dispose()
                                            adoCbDesc.Dispose()
                                            adoDaDesc = Nothing
                                            adoDsDesc = Nothing
                                            adoCbDesc = Nothing
                                            Call WriteLogFile(smLogFilePath, "[C_06_SetRoomLight]" & "step4." & "[備註資料 Set Nothing] :" & "adoDaDesc" & ";" & "adoDsDesc" & ";" & "adoCbDesc")
                                        Next
                                        mReturn.returnstatus = 1
                                        mReturn.returndescription = "資料編輯完成"
                                    End If
                                End If
                            End If
                        End If
                    Else
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "資料庫開啟失敗" 'M0002
                    End If
                End If
            End If
            Call WriteLogFile(smLogFilePath, "[C_06_SetRoomLight]" & "step5." & "[Return String] :" & JsonConvert.SerializeObject(mReturn))
            'CloseDb
            adoConnection.Close()
            adoConnection.Dispose()
            adoConnection = Nothing
            Call WriteLogFile(smLogFilePath, "[C_06_SetRoomLight]" & "step6." & "[CloseDb] :" & "adoConnection")
            Return JsonConvert.SerializeObject(mReturn)
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_06_SetRoomLight]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯房間燈號資訊異常 : " & ex.Message
            mReturn.returndescription = "編輯房間燈號資訊異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try

    End Function
    <WebMethod(Description:="取得媽媽、寶寶、陪住者基本資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_07_GetCustomer(mama_id As String, room_no As String, employee_number As String) As String
        '變數宣告
        Dim mReturn As New GetReturnSatusModel
        Dim sCustomerReturn As String = ""
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try

            Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "step1." & "[Input] :" & "mama_id:" & mama_id & ";" & "room_no:" & room_no & ";" & "employee_number:" & employee_number)
            If String.IsNullOrEmpty(mama_id) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號" 'M1027
                Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            If String.IsNullOrEmpty(room_no) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼" ' M1035
                Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            If String.IsNullOrEmpty(employee_number) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "查無操作員工工號" 'M0014
                Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '取得房間編號
                Dim mRoom As New room_list_t
                If GetRoom(adoConnection, room_no, mRoom) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼" ' M1035
                    Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得員工編號
                Dim mEmp As New employee_t
                If GetEmployeeData(adoConnection, employee_number, "", mEmp) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號" 'M0014
                    Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                Dim objJoson As JObject
                If smForeignMode <> "DEV" Then
                    If GetMamaBabyData(smForeignUrl, mama_id, sCustomerReturn) Then '連接前端資料
                        '進行JSON 字串解析
                        objJoson = JsonConvert.DeserializeObject(Of JObject)(sCustomerReturn)
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "前端產後系統連結異常" 'M0076
                        Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                Else
                    If TestMaMaGetMamaBabyData(mama_id, sCustomerReturn) Then '連接前端資料
                        '進行JSON 字串解析
                        objJoson = JsonConvert.DeserializeObject(Of JObject)(sCustomerReturn)
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "前端產後系統連結異常" 'M0076
                        Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If

                If objJoson("msgCode").ToString = "00" Then
                    Dim mamaId As String = objJoson("mamaId")
                    Dim InDate As String = objJoson("inDate")
                    Dim OutDate As String = objJoson("outDate")
                    ''優化功能
                    'InDate = InDate & " 10:00:00"
                    'OutDate = OutDate & " 13:00:00"

                    '判斷前端回傳出住時間
                    If CDate(OutDate) <= Date.Now Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = mamaId & " 媽媽出住日 " & OutDate & " 已逾期，不能進行入住設定"
                        Return JsonConvert.SerializeObject(mReturn)
                    End If

                    Dim nCustomerCnt As Int32 = 0
                    Dim nRoomCnt As Int32 = 0
                    '判斷房間是否可以訂房
                    If ChkRoomLiveCnt(mRoom.no, InDate, OutDate, nRoomCnt) Then
                        If nRoomCnt > 0 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = mRoom.room_no & "房:於" & InDate & "~" & OutDate & "已被訂房" 'M1038
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查閱訂房資料異常,請重新操作"
                        Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    '判斷媽媽ID是否有重複訂房
                    If ChkLiveCnt(mamaId, InDate, OutDate, nCustomerCnt) Then
                        If nCustomerCnt > 0 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = mamaId & ":於" & InDate & "~" & OutDate & "已有訂房" ''M1038
                            Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查閱訂房資料異常,請重新操作"
                        Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    '新增媽媽住房
                    Dim sSql As String = ""
                    sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =0"
                    Dim adoDaCustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCustomer As New DataSet
                    Dim adoDataRowCustomer As DataRow
                    Dim adoCbCustomer As New MySqlConnector.MySqlCommandBuilder(adoDaCustomer)
                    adoDaCustomer.Fill(adoDsCustomer, "customer_mama_t")
                    Dim sApp_url As String = ""
                    Dim sArcode_url As String = ""
                    Dim nBabyQty As Int32 = objJoson("babyQty")

                    sApp_url = "http://" & smAppDomain & "/APP/Index?"
                    sArcode_url = "http://" & smBabyDomain & "/APP/password?"
                    sApp_url = sApp_url & "roomno=" + encode(room_no) + "&mama=" + encode(mamaId)
                    sArcode_url = sArcode_url & "mama=" + encode(mama_id)

                    adoDaCustomer.InsertCommand = adoCbCustomer.GetInsertCommand()
                    adoDataRowCustomer = adoDsCustomer.Tables("customer_mama_t").NewRow
                    adoDataRowCustomer("room_list_no") = mRoom.no
                    adoDataRowCustomer("id_card_no") = objJoson("mamaId").ToString
                    adoDataRowCustomer("name") = objJoson("mamaName").ToString
                    adoDataRowCustomer("check_in_t") = InDate
                    adoDataRowCustomer("check_out_t") = OutDate
                    adoDataRowCustomer("pregnancy_type") = nBabyQty
                    adoDataRowCustomer("app_url") = sApp_url
                    adoDataRowCustomer("qrcode_url") = sArcode_url
                    If Convert.ToDateTime(InDate) = DateTime.Now Then
                        adoDataRowCustomer("stay_in_a_hotel") = 1
                    ElseIf Convert.ToDateTime(InDate) > DateTime.Now Then
                        adoDataRowCustomer("stay_in_a_hotel") = 2
                    ElseIf Convert.ToDateTime(OutDate) > DateTime.Now Then
                        adoDataRowCustomer("stay_in_a_hotel") = 1
                    Else
                        adoDataRowCustomer("stay_in_a_hotel") = 1
                    End If
                    adoDataRowCustomer("change_room_t") = "1911-01-01"
                    adoDataRowCustomer("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowCustomer("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowCustomer("authcode") = objJoson("authCode").ToString
                    adoDsCustomer.Tables("customer_mama_t").Rows.Add(adoDataRowCustomer)
                    adoDaCustomer.Update(adoDsCustomer.Tables("customer_mama_t"))
                    adoDsCustomer.Tables("customer_mama_t").AcceptChanges()
                    '新增媽媽門禁資料
                    Dim mMaMaData As New customer_mama_t
                    Dim bFlag As Boolean = GetCustomerMamaById(adoConnection, objJoson("mamaId"), objJoson("inDate"), mMaMaData)
                    sSql = "SELECT * FROM customer_companion_t WHERE no=0"
                    Dim adoDaCompanion As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCompanion As New DataSet
                    Dim adoDataRowCompanion As DataRow
                    Dim adoCbCompanion As New MySqlConnector.MySqlCommandBuilder(adoDaCompanion)
                    adoDaCompanion.Fill(adoDsCompanion, "customer_companion_t")
                    adoDaCompanion.InsertCommand = adoCbCompanion.GetInsertCommand()
                    '本人
                    adoDataRowCompanion = adoDsCompanion.Tables("customer_companion_t").NewRow
                    adoDataRowCompanion("customer_mama_no") = mMaMaData.no
                    adoDataRowCompanion("room_list_no") = mMaMaData.room_list_no
                    adoDataRowCompanion("id_card_no") = mMaMaData.id_card_no
                    adoDataRowCompanion("name") = mMaMaData.name
                    adoDataRowCompanion("check_in_t") = mMaMaData.check_in_t
                    adoDataRowCompanion("check_out_t") = mMaMaData.check_out_t
                    adoDataRowCompanion("phone") = " "
                    adoDataRowCompanion("relationship") = "本人"
                    adoDataRowCompanion("move_in") = 1
                    adoDataRowCompanion("access_card_no") = " "
                    adoDataRowCompanion("access_card_status") = 0
                    adoDataRowCompanion("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowCompanion("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowCompanion("employee_num") = mEmp.no
                    adoDataRowCompanion("card_serial_num") = Getin_ser("ACC")
                    adoDsCompanion.Tables("customer_companion_t").Rows.Add(adoDataRowCompanion)
                    adoDaCompanion.Update(adoDsCompanion.Tables("customer_companion_t"))
                    adoDsCompanion.Tables("customer_companion_t").AcceptChanges()
                    If String.IsNullOrEmpty(objJoson("partnerId").ToString) = False Then
                        '新增陪住者
                        adoDataRowCompanion = adoDsCompanion.Tables("customer_companion_t").NewRow
                        adoDataRowCompanion("customer_mama_no") = mMaMaData.no
                        adoDataRowCompanion("room_list_no") = mMaMaData.room_list_no
                        adoDataRowCompanion("id_card_no") = objJoson("partnerId").ToString
                        adoDataRowCompanion("name") = objJoson("partnerName").ToString
                        adoDataRowCompanion("check_in_t") = objJoson("cardStartDate").ToString
                        adoDataRowCompanion("check_out_t") = objJoson("cardEndDate").ToString
                        adoDataRowCompanion("phone") = objJoson("partnerPhone").ToString
                        adoDataRowCompanion("relationship") = objJoson("partnerRelation").ToString
                        adoDataRowCompanion("move_in") = 1
                        adoDataRowCompanion("access_card_no") = " "
                        adoDataRowCompanion("access_card_status") = 0
                        adoDataRowCompanion("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanion("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanion("employee_num") = mEmp.no
                        adoDataRowCompanion("card_serial_num") = Getin_ser("ACC")
                        adoDsCompanion.Tables("customer_companion_t").Rows.Add(adoDataRowCompanion)
                        adoDaCompanion.Update(adoDsCompanion.Tables("customer_companion_t"))
                        adoDsCompanion.Tables("customer_companion_t").AcceptChanges()
                    End If
                    '新增寶寶資訊
                    Dim mBabyList As New List(Of List_babyModel)
                    mBabyList = JsonConvert.DeserializeObject(Of List(Of List_babyModel))(objJoson("babyArr").ToString)
                    If mBabyList.Count > 0 Then
                        For ni = 0 To mBabyList.Count - 1
                            If mBabyList(ni).babyId <> "00" Then
                                '新增寶寶資訊
                                sSql = "SELECT * FROM customer_baby_t WHERE no=0"
                                Dim adoDaBaby As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoDsBaby As New DataSet
                                Dim adoDataRowBaby As DataRow
                                Dim adoCbBaby As New MySqlConnector.MySqlCommandBuilder(adoDaBaby)
                                adoDaBaby.Fill(adoDsBaby, "customer_baby_t")
                                adoDaBaby.InsertCommand = adoCbBaby.GetInsertCommand()
                                adoDataRowBaby = adoDsBaby.Tables("customer_baby_t").NewRow
                                adoDataRowBaby("customer_mama_no") = mMaMaData.no
                                adoDataRowBaby("camera_no") = 0
                                adoDataRowBaby("name") = mBabyList(ni).name.ToString
                                adoDataRowBaby("birthday") = mBabyList(ni).birthday.ToString
                                If mBabyList(ni).gender.ToString.Trim = "男" Then
                                    adoDataRowBaby("gender") = 0
                                Else
                                    adoDataRowBaby("gender") = 1
                                End If
                                adoDataRowBaby("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                                adoDataRowBaby("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                                adoDsBaby.Tables("customer_baby_t").Rows.Add(adoDataRowBaby)
                                adoDaBaby.Update(adoDsBaby.Tables("customer_baby_t"))
                                adoDsBaby.Tables("customer_baby_t").AcceptChanges()
                            End If
                        Next
                    End If
                    If smForeignMode <> "DEV" Then
                        Call SetUrl(smForeignUrl, mMaMaData.id_card_no, sApp_url, sArcode_url, "valid", sCustomerReturn)
                    End If


                    '新增備註
                    sSql = "SELECT * FROM desc_customer_mama_t WHERE no = 0"
                    Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsDesc As New DataSet
                    Dim adoDataRowDesc As DataRow
                    Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                    adoDaDesc.Fill(adoDsDesc, "desc_customer_mama_t")
                    adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                    adoDataRowDesc = adoDsDesc.Tables("desc_customer_mama_t").NewRow
                    adoDataRowDesc("description") = "新增前端媽媽、寶寶、陪住者基本資料;" & "設定APP及寶寶視訊,前端回傳LOG:" & sCustomerReturn
                    adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowDesc("customer_mama_no") = mMaMaData.no
                    adoDataRowDesc("employee_num") = mEmp.no
                    adoDsDesc.Tables("desc_customer_mama_t").Rows.Add(adoDataRowDesc)
                    adoDaDesc.Update(adoDsDesc.Tables("desc_customer_mama_t"))
                    adoDsDesc.Tables("desc_customer_mama_t").AcceptChanges()
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 1
                    mReturn.returndescription = "資料新增完成"
                    Return JsonConvert.SerializeObject(mReturn)
                    mReturn.returnstatus = 1
                    mReturn.returndescription = "成功(以新增住房資料)"
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    Dim sStatusName As String = ""
                    Select Case objJoson("msgCode").ToString
                        Case "01"
                            sStatusName = "傳入參數錯誤"
                        Case "02"
                            sStatusName = "查無此身份證號"
                        Case "03"
                            sStatusName = "此身份證號目前不是入住中產婦"
                        Case Else
                            sStatusName = "前端產後系統例外錯誤"
                    End Select
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = sStatusName
                    Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 0
                mReturn.returndescription = "資料庫開啟失敗" 'M0002
                Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_07_GetCustomer]" & "[Exception] :" & "mama_id:" & mama_id & ";" & "room_no:" & room_no & ";" & "employee_number:" & employee_number & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "取得媽媽、寶寶、陪住者基本資料異常 :" & ex.Message
            mReturn.returndescription = "取得媽媽、寶寶、陪住者基本資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得入住資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_08_GetRoomCustomer(room_no As String, mama_id As String, check_in_t As String, check_out_t As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mRoomCustomer As New GetRoomCustomerModel
        Dim sCustomerReturn As String = ""
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_08_GetRoomCustomer]" & "step1." & "[Input] :" & "room_no:" & room_no & ";" & "mama_id:" & mama_id & ";" & "check_in_t:" & check_in_t & "check_out_t:" & check_out_t)

            If String.IsNullOrEmpty(room_no) Then
                mRoomCustomer.returnstatus = 0
                mRoomCustomer.returndescription = "查詢條件錯誤，請輸入查詢條件" 'M1014
                Call WriteLogFile(smLogFilePath, "[C_08_GetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomCustomer))
                Return JsonConvert.SerializeObject(mRoomCustomer)
            Else
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim mRoom As New room_list_t
                    Dim sDate As String = DateTime.Now.AddDays(1).ToString("yyyy-MM-dd")
                    If GetRoom(adoConnection, room_no, mRoom) Then
                        sSqlWhere = sSqlWhere & " AND room_list_no=" & mRoom.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomCustomer.returnstatus = 0
                        mRoomCustomer.returndescription = "房間號碼錯誤，請輸入正確房間號碼" 'M1035
                        Call WriteLogFile(smLogFilePath, "[C_08_GetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomCustomer))
                        Return JsonConvert.SerializeObject(mRoomCustomer)
                    End If
                    If mama_id.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND id_card_no='" & mama_id & "'"
                    End If
                    If check_in_t.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND check_in_t='" & check_in_t.Trim & "'"
                    Else
                        sSqlWhere = sSqlWhere & " AND check_in_t<='" & sDate.Trim & "'"
                    End If
                    If check_out_t.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND check_out_t='" & check_out_t.Trim & "'"
                    Else
                        sSqlWhere = sSqlWhere & " AND check_out_t>='" & sDate.Trim & "'"
                    End If
                    sSqlWhere = sSqlWhere & " ORDER BY check_in_t DESC"
                    '取得媽媽入住資料
                    sSql = "SELECT * FROM customer_mama_t WHERE 0=0 " & sSqlWhere
                    Dim adoCustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoCustomerDataSet As New DataSet
                    Dim nCustomerCount As Int32
                    adoCustomer.Fill(adoCustomerDataSet, "customer_mama_t")
                    nCustomerCount = adoCustomerDataSet.Tables("customer_mama_t").Rows.Count
                    If nCustomerCount = 0 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomCustomer.returnstatus = 0
                        mRoomCustomer.returndescription = "查無資料" 'M0005
                        Call WriteLogFile(smLogFilePath, "[C_08_GetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomCustomer))
                        Return JsonConvert.SerializeObject(mRoomCustomer)
                    Else
                        '取得companion 媽媽及陪住者資料
                        sSql = "SELECT * FROM customer_companion_t WHERE customer_mama_no=" & adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("no")
                        Dim adoCompanion As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoCompanionDataSet As New DataSet
                        Dim nCompanionCount As Int32
                        adoCompanion.Fill(adoCompanionDataSet, "customer_companion_t")
                        nCompanionCount = adoCompanionDataSet.Tables("customer_companion_t").Rows.Count
                        Dim mCompanionList As New List(Of CompanionModel)
                        For nj = 0 To nCompanionCount - 1
                            Dim dCheck_in As DateTime = adoCompanionDataSet.Tables("customer_companion_t").Rows(nj)("check_in_t")
                            Dim dCheck_out As DateTime = adoCompanionDataSet.Tables("customer_companion_t").Rows(nj)("check_out_t")
                            mCompanionList.Add(New CompanionModel() With {
                                            .no = adoCompanionDataSet.Tables("customer_companion_t").Rows(nj)("no"),
                                            .companion_id = adoCompanionDataSet.Tables("customer_companion_t").Rows(nj)("id_card_no"),
                                            .companion_name = adoCompanionDataSet.Tables("customer_companion_t").Rows(nj)("name"),
                                            .companion_phone = adoCompanionDataSet.Tables("customer_companion_t").Rows(nj)("phone"),
                                            .relationship = adoCompanionDataSet.Tables("customer_companion_t").Rows(nj)("relationship"),
                                            .check_in_t = dCheck_in.ToString("yyyy-MM-dd HH:mm:ss"),
                                            .check_out_t = dCheck_out.ToString("yyyy-MM-dd HH:mm:ss"),
                                            .move_in = adoCompanionDataSet.Tables("customer_companion_t").Rows(nj)("move_in"),
                                            .access_card_no = adoCompanionDataSet.Tables("customer_companion_t").Rows(nj)("access_card_no"),
                                            .access_card_status = adoCompanionDataSet.Tables("customer_companion_t").Rows(nj)("access_card_status")
                                            })
                        Next
                        '取得寶寶資料
                        sSql = "SELECT * FROM customer_baby_t WHERE customer_mama_no=" & adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("no")
                        Dim adoBaby As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoBabyDataSet As New DataSet
                        Dim nBabyCount As Int32
                        adoBaby.Fill(adoBabyDataSet, "customer_baby_t")
                        nBabyCount = adoBabyDataSet.Tables("customer_baby_t").Rows.Count
                        Dim mBabyList As New List(Of BabyModel)
                        For nk = 0 To nBabyCount - 1
                            Dim dBirthday As DateTime = adoBabyDataSet.Tables("customer_baby_t").Rows(nk)("birthday")
                            Dim mCamera As New camera_t
                            Dim sCamera As String
                            If GetCamera(adoConnection, adoBabyDataSet.Tables("customer_baby_t").Rows(nk)("camera_no"), mCamera) Then
                                sCamera = mCamera.area_desc
                            Else
                                sCamera = ""
                            End If
                            mBabyList.Add(New BabyModel() With {
                                            .babyname = adoBabyDataSet.Tables("customer_baby_t").Rows(nk)("name"),
                                            .birthday = dBirthday.ToString("yyyy-MM-dd HH:mm:ss"),
                                            .gender = adoBabyDataSet.Tables("customer_baby_t").Rows(nk)("gender"),
                                            .camera_no = adoBabyDataSet.Tables("customer_baby_t").Rows(nk)("camera_no"),
                                            .area_desc = sCamera
                                            })
                        Next
                        Dim dNewCheck_in As DateTime = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("check_in_t")
                        Dim dNewCheck_out As DateTime = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("check_out_t")
                        Dim dNewCreated As DateTime = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("created_t")
                        Dim dChangeRoom As DateTime = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("change_room_t")
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomCustomer.returnstatus = 1
                        mRoomCustomer.returndescription = "成功"
                        mRoomCustomer.created_t = dNewCreated.ToString("yyyy-MM-dd HH:mm:ss")
                        mRoomCustomer.id_card_no = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("id_card_no")
                        mRoomCustomer.name = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("name")
                        mRoomCustomer.check_in_t = dNewCheck_in.ToString("yyyy-MM-dd HH:mm:ss")
                        mRoomCustomer.check_out_t = dNewCheck_out.ToString("yyyy-MM-dd HH:mm:ss")
                        mRoomCustomer.pregnancy_type = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("pregnancy_type")
                        mRoomCustomer.app_url = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("app_url")
                        mRoomCustomer.qrcode_url = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("qrcode_url")
                        mRoomCustomer.stay_in_a_hotel = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("stay_in_a_hotel")
                        mRoomCustomer.change_room_t = dChangeRoom.ToString("yyyy-MM-dd HH:mm:ss")
                        mRoomCustomer.authcode = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("authcode")
                        mRoomCustomer.companion = mCompanionList
                        mRoomCustomer.baby = mBabyList
                        Call WriteLogFile(smLogFilePath, "[C_08_GetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomCustomer))
                        Return JsonConvert.SerializeObject(mRoomCustomer)
                    End If
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mRoomCustomer.returnstatus = 0
                    mRoomCustomer.returndescription = "開啟資料庫失敗" 'M0002
                    Call WriteLogFile(smLogFilePath, "[C_08_GetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomCustomer))
                    Return JsonConvert.SerializeObject(mRoomCustomer)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_08_GetRoomCustomer]" & "[Exception] :" & "room_no:" & room_no & ";" & "mama_id:" & mama_id & ";" & "check_in_t:" & check_in_t & "check_out_t:" & check_out_t & ";" & ex.Message)
            mRoomCustomer.returnstatus = 0
            'mRoomCustomer.returndescription = "取得入住資料異常 :" & ex.Message
            mRoomCustomer.returndescription = "取得入住資料異常 : 請聯絡維護工程師" 'M0004
            Return JsonConvert.SerializeObject(mRoomCustomer)
        End Try
    End Function
    <WebMethod(Description:="編輯媽媽入住資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_09A_SetRoomCustomer(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step1." & "[Input] :" & sJsonString)

            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料" 'M1015
                Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式" 'M1017
                    Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得編輯資料
                Dim mSetRoomCustomer As New SetRoomCustomerModel
                mSetRoomCustomer.operatemode = objJoson("operatemode")
                mSetRoomCustomer.room_no = objJoson("room_no")
                mSetRoomCustomer.id_card_no = objJoson("id_card_no")
                If String.IsNullOrEmpty(objJoson("created_t")) Then
                    mSetRoomCustomer.created_t = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                Else
                    mSetRoomCustomer.created_t = objJoson("created_t")
                End If
                mSetRoomCustomer.name = objJoson("name")
                mSetRoomCustomer.check_in_t = objJoson("check_in_t")
                mSetRoomCustomer.check_out_t = objJoson("check_out_t")
                mSetRoomCustomer.pregnancy_type = objJoson("pregnancy_type")
                mSetRoomCustomer.stay_in_a_hotel = objJoson("stay_in_a_hotel")
                If String.IsNullOrEmpty(objJoson("change_room_t")) Then
                    mSetRoomCustomer.change_room_t = "1911-01-01"
                Else
                    mSetRoomCustomer.change_room_t = objJoson("change_room_t")
                End If
                mSetRoomCustomer.employee_number = objJoson("employee_number")
                If String.IsNullOrEmpty(objJoson("authcode")) Then
                    mSetRoomCustomer.authcode = " "
                Else
                    mSetRoomCustomer.authcode = objJoson("authcode")
                End If
                mSetRoomCustomer.description = objJoson("description")
                If objJoson("operatemode").ToString = "U" Then
                    If String.IsNullOrEmpty(mSetRoomCustomer.room_no) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼" 'M1035
                        Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.id_card_no) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號" 'M1027
                        Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.created_t) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "建檔日期錯誤"
                        Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If
                If objJoson("operatemode").ToString = "C" Then
                    If String.IsNullOrEmpty(mSetRoomCustomer.room_no) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼" 'M1035
                        Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.id_card_no) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號" 'M1027
                        Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.name) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "入住者姓名錯誤，請輸入入住者姓名" 'M1028
                        Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.check_in_t) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "入住起日錯誤，請輸入入住起日" 'M1029
                        Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.check_out_t) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "出住迄日錯誤，請輸入出住迄日" 'M1030
                        Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If mSetRoomCustomer.pregnancy_type <= 0 Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "懷孕胎別錯誤，請輸入正確的懷孕胎別" 'M1031
                        Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If mSetRoomCustomer.stay_in_a_hotel < 0 And mSetRoomCustomer.stay_in_a_hotel > 4 Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "住房狀態錯誤"
                        Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If
                If String.IsNullOrEmpty(mSetRoomCustomer.employee_number) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號" 'M0014
                    Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If Convert.ToDateTime(mSetRoomCustomer.check_in_t) <= DateTime.Now Then
                    mSetRoomCustomer.stay_in_a_hotel = 1
                ElseIf Convert.ToDateTime(mSetRoomCustomer.check_in_t) > DateTime.Now Then
                    mSetRoomCustomer.stay_in_a_hotel = 2
                ElseIf Convert.ToDateTime(mSetRoomCustomer.check_out_t) > DateTime.Now And Convert.ToDateTime(mSetRoomCustomer.check_in_t) <= DateTime.Now Then
                    mSetRoomCustomer.stay_in_a_hotel = 1
                Else
                    mSetRoomCustomer.stay_in_a_hotel = 1
                End If
                mSetRoomCustomer.check_in_t = objJoson("check_in_t")
                mSetRoomCustomer.check_out_t = objJoson("check_out_t")
                If mSetRoomCustomer.check_out_t < mSetRoomCustomer.check_in_t Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "出住時間需大於入住時間" 'M1032
                    Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '判斷前端回傳出住時間
                If CDate(mSetRoomCustomer.check_out_t) <= Date.Now Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = mSetRoomCustomer.id_card_no & " 媽媽出住日 " & mSetRoomCustomer.check_out_t & " 已逾期，不能進行入住設定"
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                '編輯資料
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim sSql As String = ""
                    Dim mReoom As New room_list_t
                    If GetRoom(adoConnection, mSetRoomCustomer.room_no, mReoom) Then
                        If mSetRoomCustomer.operatemode = "C" Then
                            sSql = "SELECT * FROM customer_mama_t WHERE no=0"
                        ElseIf mSetRoomCustomer.operatemode = "U" Then
                            sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =" & mReoom.no & " AND id_card_no='" & mSetRoomCustomer.id_card_no & "' AND created_t='" & mSetRoomCustomer.created_t & "'"
                        End If
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                        Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    Dim nNewCustomerCnt As Int32 = 0
                    Dim nRoomCnt As Int32 = 0
                    If mSetRoomCustomer.operatemode = "C" Then
                        '判斷房間是否可以訂房
                        If ChkRoomLiveCnt(mReoom.no, mSetRoomCustomer.check_in_t, mSetRoomCustomer.check_out_t, nRoomCnt) Then
                            If nRoomCnt > 0 Then
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                mReturn.returndescription = mReoom.room_no & "房:於" & mSetRoomCustomer.check_in_t & "~" & mSetRoomCustomer.check_out_t & "已被訂房!!"
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "查閱訂房資料異常,請重新操作"
                            Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                        '判斷媽媽ID是否有重複訂房
                        If ChkLiveCnt(mSetRoomCustomer.id_card_no, mSetRoomCustomer.check_in_t, mSetRoomCustomer.check_out_t, nNewCustomerCnt) Then
                            If nNewCustomerCnt > 0 Then
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                mReturn.returndescription = mSetRoomCustomer.id_card_no & ":於" & mSetRoomCustomer.check_in_t & "~" & mSetRoomCustomer.check_out_t & "已有訂房!!"
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "查閱訂房資料異常,請重新操作"
                            Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    End If
                    Dim adoDaCustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCustomer As New DataSet
                    Dim adoDataRowCustomer As DataRow
                    Dim adoCbCustomer As New MySqlConnector.MySqlCommandBuilder(adoDaCustomer)
                    adoDaCustomer.Fill(adoDsCustomer, "customer_mama_t")
                    Dim nCustomerCnt As Long = adoDsCustomer.Tables("customer_mama_t").Rows.Count
                    If mSetRoomCustomer.operatemode = "U" And nCustomerCnt = 0 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無入住資料" 'M0006
                        Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    Dim sApp_url As String = ""
                    Dim sArcode_url As String = ""

                    sApp_url = "http://" & smAppDomain & "/APP/Index?"
                    sArcode_url = "http://" & smBabyDomain & "/APP/password?"
                    sApp_url = sApp_url & "roomno=" + encode(mSetRoomCustomer.room_no) + "&mama=" + encode(mSetRoomCustomer.id_card_no)
                    sArcode_url = sArcode_url & "mama=" + encode(mSetRoomCustomer.id_card_no)
                    Dim sCustomerReturn As String = ""
                    If smForeignMode <> "DEV" Then
                        Call SetUrl(smForeignUrl, mSetRoomCustomer.id_card_no, sApp_url, sArcode_url, "valid", sCustomerReturn)
                    End If
                    If mSetRoomCustomer.operatemode = "C" Then
                        '新增住房資料
                        adoDaCustomer.InsertCommand = adoCbCustomer.GetInsertCommand()
                        adoDataRowCustomer = adoDsCustomer.Tables("customer_mama_t").NewRow
                        adoDataRowCustomer("room_list_no") = mReoom.no
                        adoDataRowCustomer("id_card_no") = mSetRoomCustomer.id_card_no
                        adoDataRowCustomer("name") = mSetRoomCustomer.name
                        adoDataRowCustomer("check_in_t") = mSetRoomCustomer.check_in_t
                        adoDataRowCustomer("check_out_t") = mSetRoomCustomer.check_out_t
                        adoDataRowCustomer("pregnancy_type") = mSetRoomCustomer.pregnancy_type
                        adoDataRowCustomer("app_url") = sApp_url
                        adoDataRowCustomer("qrcode_url") = sArcode_url
                        adoDataRowCustomer("stay_in_a_hotel") = mSetRoomCustomer.stay_in_a_hotel
                        adoDataRowCustomer("change_room_t") = mSetRoomCustomer.change_room_t
                        adoDataRowCustomer("created_t") = mSetRoomCustomer.created_t
                        adoDataRowCustomer("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCustomer("authcode") = mSetRoomCustomer.authcode
                        adoDsCustomer.Tables("customer_mama_t").Rows.Add(adoDataRowCustomer)
                        adoDaCustomer.Update(adoDsCustomer.Tables("customer_mama_t"))
                        adoDsCustomer.Tables("customer_mama_t").AcceptChanges()
                        ''SAM 2022/8/9 新增入住燈號控制
                        ''變更房間狀態 1 入住
                        'Dim sUpdateSql As String = ""
                        'Dim bFlagRoom As Boolean
                        'Dim adoTraUpateCommand As New MySqlConnector.MySqlCommand
                        'adoTraUpateCommand.Connection = adoConnection
                        'adoTraUpateCommand.CommandTimeout = 0
                        'Dim mLightSet As New light_setting_t
                        'bFlagRoom = GetLightSettingByCode(adoConnection, 1, mLightSet)
                        'Dim nStatus1_no As Int32 = mLightSet.no
                        ''設定燈號
                        'Dim mRoomLightSet As New room_light_setting_t
                        'bFlagRoom = GetRoomLightSet(adoConnection, mReoom.no, mRoomLightSet)
                        'Call wsWeakControl.A01_SetDoorlight(mRoomLightSet.ip_address, mLightSet.r, mLightSet.g, mLightSet.b, 50)
                        'sUpdateSql = "UPDATE room_light_setting_t SET status=0 WHERE room_list_no =" & mReoom.no & " AND light_setting_no <> " & nStatus1_no
                        'adoTraUpateCommand.CommandText = sUpdateSql
                        'adoTraUpateCommand.ExecuteNonQuery()
                        'sUpdateSql = "UPDATE room_light_setting_t SET status=1 WHERE room_list_no =" & mReoom.no & " AND light_setting_no = " & nStatus1_no
                        'adoTraUpateCommand.CommandText = sUpdateSql
                        'adoTraUpateCommand.ExecuteNonQuery()

                    ElseIf mSetRoomCustomer.operatemode = "U" Then
                        '新更新住房資料
                        adoDaCustomer.UpdateCommand = adoCbCustomer.GetUpdateCommand
                        adoDataRowCustomer = adoDsCustomer.Tables("customer_mama_t").Rows(0)
                        If mSetRoomCustomer.name.Trim <> "" Then
                            adoDataRowCustomer("name") = mSetRoomCustomer.name
                        End If
                        If mSetRoomCustomer.check_in_t.Trim <> "" Then
                            adoDataRowCustomer("check_in_t") = mSetRoomCustomer.check_in_t
                        End If
                        If mSetRoomCustomer.check_out_t.Trim <> "" Then
                            adoDataRowCustomer("check_out_t") = mSetRoomCustomer.check_out_t
                        End If
                        If mSetRoomCustomer.pregnancy_type > 0 Then
                            adoDataRowCustomer("pregnancy_type") = mSetRoomCustomer.pregnancy_type
                        End If
                        If mSetRoomCustomer.stay_in_a_hotel >= 0 And mSetRoomCustomer.stay_in_a_hotel <= 4 Then
                            adoDataRowCustomer("stay_in_a_hotel") = mSetRoomCustomer.stay_in_a_hotel
                        End If
                        If mSetRoomCustomer.change_room_t.Trim <> "" Then
                            adoDataRowCustomer("change_room_t") = mSetRoomCustomer.change_room_t
                        End If
                        adoDataRowCustomer("app_url") = sApp_url
                        adoDataRowCustomer("qrcode_url") = sArcode_url
                        adoDataRowCustomer("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        '2021/11/14 前端未加驗證碼輸入更新時先不處理驗證碼更新
                        adoDataRowCustomer("authcode") = mSetRoomCustomer.authcode
                        adoDaCustomer.Update(adoDsCustomer.Tables("customer_mama_t"))
                        adoDsCustomer.Tables("customer_mama_t").AcceptChanges()
                    End If
                    Dim mEmp As New employee_t
                    Dim mMama As New customer_mama_t
                    Dim bFlag As Boolean = GetEmployeeData(adoConnection, mSetRoomCustomer.employee_number, "", mEmp)
                    bFlag = GetCustomerMamaById(adoConnection, mSetRoomCustomer.id_card_no, mSetRoomCustomer.check_in_t, mMama)
                    '新增備註資料
                    sSql = "SELECT * FROM desc_customer_mama_t WHERE no = 0"
                    Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsDesc As New DataSet
                    Dim adoDataRowDesc As DataRow
                    Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                    adoDaDesc.Fill(adoDsDesc, "desc_customer_mama_t")
                    adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                    adoDataRowDesc = adoDsDesc.Tables("desc_customer_mama_t").NewRow
                    adoDataRowDesc("description") = mSetRoomCustomer.description & ";" & "設定APP及寶寶視訊,前端回傳LOG:" & sCustomerReturn
                    adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowDesc("customer_mama_no") = mMama.no
                    adoDataRowDesc("employee_num") = mEmp.no
                    adoDsDesc.Tables("desc_customer_mama_t").Rows.Add(adoDataRowDesc)
                    adoDaDesc.Update(adoDsDesc.Tables("desc_customer_mama_t"))
                    adoDsDesc.Tables("desc_customer_mama_t").AcceptChanges()
                    If mSetRoomCustomer.operatemode = "C" Then
                        '新增媽媽門禁資料
                        sSql = "SELECT * FROM customer_companion_t WHERE no=0"
                        Dim adoDaCompanion As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsCompanion As New DataSet
                        Dim adoDataRowCompanion As DataRow
                        Dim adoCbCompanion As New MySqlConnector.MySqlCommandBuilder(adoDaCompanion)
                        adoDaCompanion.Fill(adoDsCompanion, "customer_companion_t")
                        adoDaCompanion.InsertCommand = adoCbCompanion.GetInsertCommand()
                        '本人
                        adoDataRowCompanion = adoDsCompanion.Tables("customer_companion_t").NewRow
                        adoDataRowCompanion("customer_mama_no") = mMama.no
                        adoDataRowCompanion("room_list_no") = mMama.room_list_no
                        adoDataRowCompanion("id_card_no") = mMama.id_card_no
                        adoDataRowCompanion("name") = mMama.name
                        adoDataRowCompanion("check_in_t") = mMama.check_in_t
                        adoDataRowCompanion("check_out_t") = mMama.check_out_t
                        adoDataRowCompanion("phone") = " "
                        adoDataRowCompanion("relationship") = "本人"
                        adoDataRowCompanion("move_in") = 1
                        adoDataRowCompanion("access_card_no") = " "
                        adoDataRowCompanion("access_card_status") = 0
                        adoDataRowCompanion("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanion("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanion("employee_num") = mEmp.no
                        adoDataRowCompanion("card_serial_num") = Getin_ser("ACC")
                        adoDsCompanion.Tables("customer_companion_t").Rows.Add(adoDataRowCompanion)
                        adoDaCompanion.Update(adoDsCompanion.Tables("customer_companion_t"))
                        adoDsCompanion.Tables("customer_companion_t").AcceptChanges()
                    End If
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If mSetRoomCustomer.operatemode = "C" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料新增完成"
                    Else
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料更新完成"
                    End If
                    Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗" 'M0002
                    Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_09A_SetRoomCustomer]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯媽媽入住資料異常 :" & ex.Message
            mReturn.returndescription = "編輯媽媽入住資料異常 : 請聯絡維護工程師" 'M0004
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="編輯媽媽及陪住者資料(門禁卡設定)")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_09B_SetRoomCompanion(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料" 'M1015
                Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式" 'M1017
                    Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得編輯資料
                Dim mSetRoomCustomer As New SetRoomCompanionModel
                mSetRoomCustomer.operatemode = objJoson("operatemode")
                mSetRoomCustomer.no = objJoson("no")
                mSetRoomCustomer.room_no = objJoson("room_no")
                mSetRoomCustomer.id_card_no = objJoson("id_card_no")
                mSetRoomCustomer.created_t = objJoson("created_t")
                mSetRoomCustomer.companion_id = objJoson("companion_id")
                mSetRoomCustomer.companion_name = objJoson("companion_name")
                mSetRoomCustomer.check_out_t = objJoson("check_out_t")
                mSetRoomCustomer.companion_phone = objJoson("companion_phone")
                mSetRoomCustomer.relationship = objJoson("relationship")
                mSetRoomCustomer.check_in_t = objJoson("check_in_t")
                mSetRoomCustomer.check_out_t = objJoson("check_out_t")
                mSetRoomCustomer.move_in = objJoson("move_in")
                mSetRoomCustomer.access_card_no = objJoson("access_card_no")
                mSetRoomCustomer.access_card_status = objJoson("access_card_status")
                mSetRoomCustomer.employee_number = objJoson("employee_number")
                If objJoson("operatemode").ToString = "U" Then
                    If mSetRoomCustomer.no <= 0 Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "陪住者編號錯誤，請輸入正確的陪住者編號" 'M1033
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.room_no) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼" 'M1035
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.id_card_no) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號" 'M1027
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.created_t) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "建立日期錯誤"
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.companion_id) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "請輸入媽媽及陪住者身份證號"
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If
                If objJoson("operatemode").ToString = "C" Then
                    If mSetRoomCustomer.no <> 0 Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "陪住者編號錯誤，請輸入正確的陪住者編號" 'M1033
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.room_no) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼" 'M1035
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.companion_id) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "請輸入媽媽及陪住者身份證號"
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.companion_name) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "請輸入媽媽及陪住者姓名"
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.companion_phone) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "請輸入媽媽及陪住者連絡電話"
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.relationship) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "請輸入與入住媽媽關係"
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.check_in_t) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "請輸入卡片有效起日"
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.check_out_t) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "請輸入卡片有效迄日"
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If mSetRoomCustomer.move_in <> 0 And mSetRoomCustomer.move_in <> 1 Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "入住狀態錯誤"
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.access_card_no.Trim) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "門禁卡號錯誤，請輸入門禁卡號"
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If mSetRoomCustomer.access_card_status <> 0 And mSetRoomCustomer.access_card_status <> 1 Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "卡片狀態錯誤，請輸入正確卡片狀態" 'M1034
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If

                If String.IsNullOrEmpty(mSetRoomCustomer.employee_number) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號"
                    Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '編輯資料
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim sSql As String = ""
                    Dim mReoom As New room_list_t
                    If GetRoom(adoConnection, mSetRoomCustomer.room_no, mReoom) Then
                        sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =" & mReoom.no & " AND id_card_no='" & mSetRoomCustomer.id_card_no & "' AND created_t='" & mSetRoomCustomer.created_t & "'"
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    Dim adoDaCustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCustomer As New DataSet
                    Dim adoCbCustomer As New MySqlConnector.MySqlCommandBuilder(adoDaCustomer)
                    adoDaCustomer.Fill(adoDsCustomer, "customer_mama_t")
                    Dim nCustomerCnt As Long = adoDsCustomer.Tables("customer_mama_t").Rows.Count
                    If nCustomerCnt = 0 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無入住資料"
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    Dim mEmp As New employee_t
                    If GetEmployeeData(adoConnection, mSetRoomCustomer.employee_number, "", mEmp) = False Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無操作員工工號"
                        Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    '門禁卡片設定的卡片，有一張以上的時候，要限制卡片出/入住的時間一致
                    'sSql = "SELECT * FROM customer_companion_t WHERE room_list_no =" & mReoom.no & " AND id_card_no='" & mSetRoomCustomer.id_card_no & "'  AND check_in_t<='" & Now.ToString("yyyy-MM-dd HH:mm:ss") & "' AND check_out_t>='" & Now.ToString("yyyy-MM-dd HH:mm:ss") & "'"
                    sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =" & mReoom.no & "  AND check_in_t<='" & Now.ToString("yyyy-MM-dd HH:mm:ss") & "' AND check_out_t>='" & Now.ToString("yyyy-MM-dd HH:mm:ss") & "'"
                    Dim adoDaCompanionNew As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCompanionNew As New DataSet
                    Dim adoCbCompanionNew As New MySqlConnector.MySqlCommandBuilder(adoDaCompanionNew)
                    adoDaCompanionNew.Fill(adoDsCompanionNew, "customer_companion_t")
                    Dim nCompanionNewCnt As Long = adoDsCompanionNew.Tables("customer_companion_t").Rows.Count
                    If nCompanionNewCnt >= 1 Then
                        If mSetRoomCustomer.check_in_t <> adoDsCompanionNew.Tables("customer_companion_t").Rows(0)("check_in_t") Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "門禁卡片起迄日，需與入住時間起迄日設定一致!" & vbCrLf & "入住時間起:" & adoDsCompanionNew.Tables("customer_companion_t").Rows(0)("check_in_t") & vbCrLf & "入住時間迄:" & adoDsCompanionNew.Tables("customer_companion_t").Rows(0)("check_out_t")
                            Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                        If mSetRoomCustomer.check_out_t <> adoDsCompanionNew.Tables("customer_companion_t").Rows(0)("check_out_t") Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "門禁卡片起迄日，需與入住時間起迄日設定一致!" & vbCrLf & "入住時間起:" & adoDsCompanionNew.Tables("customer_companion_t").Rows(0)("check_in_t") & vbCrLf & "入住時間迄:" & adoDsCompanionNew.Tables("customer_companion_t").Rows(0)("check_out_t")
                            Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    End If
                    '判斷卡號是否重複輸入
                    sSql = "SELECT * FROM customer_companion_t WHERE  check_in_t<='" & Now.ToString("yyyy-MM-dd HH:mm:ss") & "' AND check_out_t>='" & Now.ToString("yyyy-MM-dd HH:mm:ss") & "' AND access_card_no ='" & mSetRoomCustomer.access_card_no.Trim & "' AND access_card_status=1"
                    Dim adoDaCompanionCard As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCompanionCard As New DataSet
                    Dim adoCbCompanionCard As New MySqlConnector.MySqlCommandBuilder(adoDaCompanionCard)
                    adoDaCompanionCard.Fill(adoDsCompanionCard, "customer_companion_t_Card")
                    Dim nCompanionCardCnt As Long = adoDsCompanionCard.Tables("customer_companion_t_Card").Rows.Count
                    If mSetRoomCustomer.operatemode = "C" Then
                        If nCompanionCardCnt >= 1 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "門禁卡號設定重複 " & mSetRoomCustomer.access_card_no.Trim
                            Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    ElseIf mSetRoomCustomer.operatemode = "U" Then
                        If nCompanionCardCnt > 1 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "門禁卡號設定重複 " & mSetRoomCustomer.access_card_no.Trim
                            Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    End If
                    If mSetRoomCustomer.operatemode = "C" Then
                        '新增陪住者資料
                        sSql = "SELECT * FROM customer_companion_t WHERE no=0"
                        Dim adoDaCompanion As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsCompanion As New DataSet
                        Dim adoDataRowCompanion As DataRow
                        Dim adoCbCompanion As New MySqlConnector.MySqlCommandBuilder(adoDaCompanion)
                        adoDaCompanion.Fill(adoDsCompanion, "customer_companion_t")
                        adoDaCompanion.InsertCommand = adoCbCompanion.GetInsertCommand()
                        adoDataRowCompanion = adoDsCompanion.Tables("customer_companion_t").NewRow
                        adoDataRowCompanion("customer_mama_no") = adoDsCustomer.Tables("customer_mama_t").Rows(0)("no")
                        adoDataRowCompanion("room_list_no") = adoDsCustomer.Tables("customer_mama_t").Rows(0)("room_list_no")
                        adoDataRowCompanion("id_card_no") = mSetRoomCustomer.companion_id
                        adoDataRowCompanion("name") = mSetRoomCustomer.companion_name
                        adoDataRowCompanion("check_in_t") = mSetRoomCustomer.check_in_t
                        adoDataRowCompanion("check_out_t") = mSetRoomCustomer.check_out_t
                        adoDataRowCompanion("phone") = mSetRoomCustomer.companion_phone
                        adoDataRowCompanion("relationship") = mSetRoomCustomer.relationship
                        adoDataRowCompanion("move_in") = mSetRoomCustomer.move_in
                        adoDataRowCompanion("access_card_no") = mSetRoomCustomer.access_card_no.Trim
                        adoDataRowCompanion("access_card_status") = mSetRoomCustomer.access_card_status
                        adoDataRowCompanion("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanion("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanion("employee_num") = mEmp.no
                        adoDataRowCompanion("card_serial_num") = Getin_ser("ACC")
                        adoDsCompanion.Tables("customer_companion_t").Rows.Add(adoDataRowCompanion)
                        adoDaCompanion.Update(adoDsCompanion.Tables("customer_companion_t"))
                        adoDsCompanion.Tables("customer_companion_t").AcceptChanges()
                    ElseIf mSetRoomCustomer.operatemode = "U" Then
                        '更新陪住者資料
                        sSql = "SELECT * FROM customer_companion_t WHERE no=" & mSetRoomCustomer.no
                        'sSql = "SELECT * FROM customer_companion_t WHERE no=" & mSetRoomCustomer.no & " AND id_card_no='" & mSetRoomCustomer.companion_id & "' AND customer_mama_no=" & adoDsCustomer.Tables("customer_mama_t").Rows(0)("no")
                        Dim adoDaCompanion As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsCompanion As New DataSet
                        Dim adoDataRowCompanion As DataRow
                        Dim adoCbCompanion As New MySqlConnector.MySqlCommandBuilder(adoDaCompanion)
                        adoDaCompanion.Fill(adoDsCompanion, "customer_companion_t")
                        If adoDsCompanion.Tables("customer_companion_t").Rows.Count = 0 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "查無媽媽及陪住者資料"
                            Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        Else
                            adoDaCompanion.UpdateCommand = adoCbCompanion.GetUpdateCommand
                            adoDataRowCompanion = adoDsCompanion.Tables("customer_companion_t").Rows(0)
                            If mSetRoomCustomer.companion_id.Trim <> "" Then
                                adoDataRowCompanion("id_card_no") = mSetRoomCustomer.companion_id
                            End If
                            If mSetRoomCustomer.companion_name.Trim <> "" Then
                                adoDataRowCompanion("name") = mSetRoomCustomer.companion_name
                            End If
                            If mSetRoomCustomer.check_in_t.Trim <> "" Then
                                adoDataRowCompanion("check_in_t") = mSetRoomCustomer.check_in_t
                            End If
                            If mSetRoomCustomer.check_out_t.Trim <> "" Then
                                adoDataRowCompanion("check_out_t") = mSetRoomCustomer.check_out_t
                            End If
                            If mSetRoomCustomer.companion_phone.Trim <> "" Then
                                adoDataRowCompanion("phone") = mSetRoomCustomer.companion_phone
                            End If
                            If mSetRoomCustomer.relationship.Trim <> "" Then
                                adoDataRowCompanion("relationship") = mSetRoomCustomer.relationship
                            End If
                            If mSetRoomCustomer.move_in = 0 Or mSetRoomCustomer.move_in = 1 Then
                                adoDataRowCompanion("move_in") = mSetRoomCustomer.move_in
                            End If
                            If mSetRoomCustomer.access_card_no.Trim <> "" Then
                                adoDataRowCompanion("access_card_no") = mSetRoomCustomer.access_card_no.Trim
                            End If
                            If mSetRoomCustomer.access_card_status = 0 Or mSetRoomCustomer.access_card_status = 1 Then
                                adoDataRowCompanion("access_card_status") = mSetRoomCustomer.access_card_status
                            End If
                            adoDataRowCompanion("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowCompanion("employee_num") = mEmp.no
                            adoDaCompanion.Update(adoDsCompanion.Tables("customer_companion_t"))
                            adoDsCompanion.Tables("customer_companion_t").AcceptChanges()
                        End If
                    End If
                    '新增備註資料
                    sSql = "SELECT * FROM desc_customer_mama_t WHERE no = 0"
                    Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsDesc As New DataSet
                    Dim adoDataRowDesc As DataRow
                    Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                    adoDaDesc.Fill(adoDsDesc, "desc_customer_mama_t")
                    adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                    adoDataRowDesc = adoDsDesc.Tables("desc_customer_mama_t").NewRow
                    If mSetRoomCustomer.operatemode = "C" Then
                        adoDataRowDesc("description") = "新增媽媽及陪住者資料(門禁卡設定)"
                    Else
                        adoDataRowDesc("description") = "更新媽媽及陪住者資料(門禁卡設定)"
                    End If
                    adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowDesc("customer_mama_no") = adoDsCustomer.Tables("customer_mama_t").Rows(0)("no")
                    adoDataRowDesc("employee_num") = mEmp.no
                    adoDsDesc.Tables("desc_customer_mama_t").Rows.Add(adoDataRowDesc)
                    adoDaDesc.Update(adoDsDesc.Tables("desc_customer_mama_t"))
                    adoDsDesc.Tables("desc_customer_mama_t").AcceptChanges()
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If mSetRoomCustomer.operatemode = "C" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料新增完成"
                    Else
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料更新完成"
                    End If
                    Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_09B_SetRoomCompanion]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯媽媽及陪住者資料(門禁卡設定)異常 :" & ex.Message
            mReturn.returndescription = "編輯媽媽及陪住者資料(門禁卡設定)異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="編輯寶寶資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_09C_SetRoomBaby(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料"
                Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式"
                    Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                Dim nOut As Int32
                If Int32.TryParse(objJoson("camera_no").ToString, nOut) = False Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "寶寶鏡頭錯誤，請設定寶寶鏡頭"
                    Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If Int32.TryParse(objJoson("gender").ToString, nOut) = False Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "寶寶性別錯誤，請設定寶寶性別"
                    Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得編輯資料
                Dim mSetRoomCustomer As New SetRoomBabyModel
                mSetRoomCustomer.operatemode = objJoson("operatemode")
                mSetRoomCustomer.room_no = objJoson("room_no")
                mSetRoomCustomer.id_card_no = objJoson("id_card_no")
                mSetRoomCustomer.created_t = objJoson("created_t")
                mSetRoomCustomer.babyname = objJoson("babyname")
                mSetRoomCustomer.birthday = objJoson("birthday")
                mSetRoomCustomer.gender = objJoson("gender")
                mSetRoomCustomer.camera_no = objJoson("camera_no")
                mSetRoomCustomer.employee_number = objJoson("employee_number")
                If objJoson("operatemode").ToString = "U" Then
                    If String.IsNullOrEmpty(mSetRoomCustomer.room_no) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                        Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.id_card_no) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號"
                        Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.created_t) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "建立日期錯誤"
                        Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.babyname) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "寶寶暱稱錯誤，請輸入寶寶暱稱"
                        Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If
                If objJoson("operatemode").ToString = "C" Then
                    If String.IsNullOrEmpty(mSetRoomCustomer.room_no) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                        Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.id_card_no) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號"
                        Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.babyname) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "寶寶暱稱錯誤，請輸入寶寶暱稱"
                        Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetRoomCustomer.birthday) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "寶寶出生日期錯誤，請輸入寶寶出生日期"
                        Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If

                    If mSetRoomCustomer.gender <> 0 And mSetRoomCustomer.gender <> 1 Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "寶寶性別錯誤，請設定寶寶性別"
                        Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If

                End If
                If String.IsNullOrEmpty(mSetRoomCustomer.employee_number) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號"
                    Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '編輯資料
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim sSql As String = ""
                    Dim mReoom As New room_list_t
                    If GetRoom(adoConnection, mSetRoomCustomer.room_no, mReoom) Then
                        sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =" & mReoom.no & " AND id_card_no='" & mSetRoomCustomer.id_card_no & "' AND created_t='" & mSetRoomCustomer.created_t & "'"
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                        Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    Dim adoDaCustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCustomer As New DataSet
                    Dim adoCbCustomer As New MySqlConnector.MySqlCommandBuilder(adoDaCustomer)
                    adoDaCustomer.Fill(adoDsCustomer, "customer_mama_t")
                    Dim nCustomerCnt As Long = adoDsCustomer.Tables("customer_mama_t").Rows.Count
                    If nCustomerCnt = 0 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無入住資料"
                        Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    Dim mEmp As New employee_t
                    If GetEmployeeData(adoConnection, mSetRoomCustomer.employee_number, "", mEmp) = False Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無操作員工工號"
                        Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If mSetRoomCustomer.operatemode = "C" Then
                        '新增寶寶資料
                        sSql = "SELECT * FROM customer_baby_t WHERE no=0"
                        Dim adoDaBaby As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsBaby As New DataSet
                        Dim adoDataRowBaby As DataRow
                        Dim adoCbBaby As New MySqlConnector.MySqlCommandBuilder(adoDaBaby)
                        adoDaBaby.Fill(adoDsBaby, "customer_baby_t")
                        adoDaBaby.InsertCommand = adoCbBaby.GetInsertCommand()
                        adoDataRowBaby = adoDsBaby.Tables("customer_baby_t").NewRow
                        adoDataRowBaby("customer_mama_no") = adoDsCustomer.Tables("customer_mama_t").Rows(0)("no")
                        adoDataRowBaby("camera_no") = mSetRoomCustomer.camera_no
                        adoDataRowBaby("name") = mSetRoomCustomer.babyname
                        adoDataRowBaby("birthday") = mSetRoomCustomer.birthday
                        adoDataRowBaby("gender") = mSetRoomCustomer.gender
                        adoDataRowBaby("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowBaby("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDsBaby.Tables("customer_baby_t").Rows.Add(adoDataRowBaby)
                        adoDaBaby.Update(adoDsBaby.Tables("customer_baby_t"))
                        adoDsBaby.Tables("customer_baby_t").AcceptChanges()
                    ElseIf mSetRoomCustomer.operatemode = "U" Then
                        '更新寶寶資料
                        sSql = "SELECT * FROM customer_baby_t WHERE customer_mama_no=" & adoDsCustomer.Tables("customer_mama_t").Rows(0)("no") & " AND name='" & mSetRoomCustomer.babyname & "'"
                        Dim adoDaBaby As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsBaby As New DataSet
                        Dim adoDataRowBaby As DataRow
                        Dim adoCbBaby As New MySqlConnector.MySqlCommandBuilder(adoDaBaby)
                        adoDaBaby.Fill(adoDsBaby, "customer_baby_t")
                        If adoDsBaby.Tables("customer_baby_t").Rows.Count = 0 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "查無寶寶資料"
                            Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        Else
                            adoDaBaby.UpdateCommand = adoCbBaby.GetUpdateCommand
                            adoDataRowBaby = adoDsBaby.Tables("customer_baby_t").Rows(0)
                            If mSetRoomCustomer.camera_no > 0 Then
                                adoDataRowBaby("camera_no") = mSetRoomCustomer.camera_no
                            End If
                            If mSetRoomCustomer.babyname.Trim <> "" Then
                                adoDataRowBaby("name") = mSetRoomCustomer.babyname
                            End If
                            If mSetRoomCustomer.birthday.Trim <> "" Then
                                adoDataRowBaby("birthday") = mSetRoomCustomer.birthday
                            End If
                            If mSetRoomCustomer.gender = 0 Or mSetRoomCustomer.gender = 1 Then
                                adoDataRowBaby("gender") = mSetRoomCustomer.gender
                            End If
                            adoDataRowBaby("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDaBaby.Update(adoDsBaby.Tables("customer_baby_t"))
                            adoDsBaby.Tables("customer_baby_t").AcceptChanges()
                        End If
                    End If
                    '新增備註資料
                    sSql = "SELECT * FROM desc_customer_mama_t WHERE no = 0"
                    Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsDesc As New DataSet
                    Dim adoDataRowDesc As DataRow
                    Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                    adoDaDesc.Fill(adoDsDesc, "desc_customer_mama_t")
                    adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                    adoDataRowDesc = adoDsDesc.Tables("desc_customer_mama_t").NewRow
                    If mSetRoomCustomer.operatemode = "C" Then
                        adoDataRowDesc("description") = "新增寶寶資料"
                    Else
                        adoDataRowDesc("description") = "更新寶寶資料"
                    End If
                    adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowDesc("customer_mama_no") = adoDsCustomer.Tables("customer_mama_t").Rows(0)("no")
                    adoDataRowDesc("employee_num") = mEmp.no
                    adoDsDesc.Tables("desc_customer_mama_t").Rows.Add(adoDataRowDesc)
                    adoDaDesc.Update(adoDsDesc.Tables("desc_customer_mama_t"))
                    adoDsDesc.Tables("desc_customer_mama_t").AcceptChanges()
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If mSetRoomCustomer.operatemode = "C" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料新增完成"
                    Else
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料更新完成"
                    End If
                    Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_09C_SetRoomBaby]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯寶寶資料異常 :" & ex.Message
            mReturn.returndescription = "編輯寶寶資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="媽媽房卡設定")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_10_SetRoomCard(access_card_no As String) As String
        '公區門禁及媽媽房設定
        Dim mReturn As New GetReturnSatusModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim sSql As String = ""
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_10_SetRoomCard]" & "step1." & "[Input] :" & "access_card_no:" & access_card_no)
            If Len(access_card_no.Trim) <> 11 Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "門禁卡號格式錯誤：共11碼含分隔符號，範例 12345:12345"
                Call WriteLogFile(smLogFilePath, "[C_10_SetRoomCard]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim mCompanion As New customer_companion_t
                    Dim mRoom As New room_list_t
                    'sSql = "SELECT * FROM customer_companion_t WHERE access_card_no='" & access_card_no.Trim & "' AND check_in_t <='" & DateTime.Now.AddDays(1).ToString("yyyy-MM-dd") & "' AND check_out_t>='" & DateTime.Now.ToString("yyyy-MM-dd") & "'"
                    sSql = "SELECT * FROM customer_companion_t WHERE access_card_no='" & access_card_no.Trim & "'  AND check_out_t>='" & DateTime.Now.ToString("yyyy-MM-dd") & "' AND access_card_status=1 ORDER BY no DESC "
                    Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDataSet As New DataSet
                    adoAdapter.Fill(adoDataSet, "TmpCode")
                    If adoDataSet.Tables("TmpCode").Rows.Count = 0 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無資料"
                        Call WriteLogFile(smLogFilePath, "[C_10_SetRoomCard]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    ElseIf adoDataSet.Tables("TmpCode").Rows.Count >= 1 Then
                        If adoDataSet.Tables("TmpCode").Rows(0)("access_card_status") = 0 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "此為無效卡片，不可進行設定"
                            Call WriteLogFile(smLogFilePath, "[C_10_SetRoomCard]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        Else
                            For nj = 0 To adoDataSet.Tables("TmpCode").Rows.Count - 1
                                If GetRoom(adoConnection, adoDataSet.Tables("TmpCode").Rows(nj)("room_list_no"), mRoom) Then
                                    Dim nCardSerial As Int32
                                    '房門卡設定
                                    'Dim sDateIn As String = DateTime.Now.ToString("yyyyMMdd") & "000000"
                                    'Dim sDateOut As String = DateTime.Now.AddMonths(3).ToString("yyyyMMdd") & "000000"
                                    Dim dChinDate As DateTime = adoDataSet.Tables("TmpCode").Rows(nj)("check_in_t")
                                    Dim dChoutDate As DateTime = adoDataSet.Tables("TmpCode").Rows(nj)("check_out_t")
                                    Dim sDateIn As String = dChinDate.ToString("yyyyMMdd") & "000000"
                                    Dim sDateOut As String = dChoutDate.AddDays(1).ToString("yyyyMMdd") & "000000"
                                    If wsWeakControl.A02_SetCardInfo(mRoom.room_no, sDateIn, sDateOut).bReturnFlag Then
                                        '門禁卡設定
                                        If smAreaNmae = "內湖" Then
                                            Select Case mRoom.default_setting_no
                                                Case 1
                                                    sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no =4 ORDER BY access_ctl_list_no"
                                                Case 2
                                                    sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no = 3 ORDER BY access_ctl_list_no"
                                                Case 3
                                                    sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no = 2 ORDER BY access_ctl_list_no"
                                            End Select
                                        ElseIf smAreaNmae = "新竹" Then
                                            Select Case mRoom.default_setting_no
                                                Case 1
                                                    sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no =19 ORDER BY access_ctl_list_no"
                                                Case 2
                                                    sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no = 20 ORDER BY access_ctl_list_no"
                                            End Select
                                        Else
                                            Select Case mRoom.default_setting_no
                                                Case 1
                                                    sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no =4 ORDER BY access_ctl_list_no"
                                                Case 2
                                                    sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no = 3 ORDER BY access_ctl_list_no"
                                                Case 3
                                                    sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no = 2 ORDER BY access_ctl_list_no"
                                            End Select
                                        End If

                                        Dim adoAccess_Ctl As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                        Dim adoAccess_CtlDataSet As New DataSet
                                        Dim nAccess_CtlCount As Int32
                                        Dim mAccess_Ctl As New List(Of access_ctl_permissionModel)
                                        adoAccess_Ctl.Fill(adoAccess_CtlDataSet, "access_ctl_permission_t")
                                        nAccess_CtlCount = adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows.Count
                                        nCardSerial = adoDataSet.Tables("TmpCode").Rows(nj)("card_serial_num")
                                        For ni = 0 To nAccess_CtlCount - 1
                                            '取得讀卡機IPADDRES
                                            Dim mAccessCtlList As New access_ctl_list_t
                                            If GetAccessCtlListData(adoConnection, adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows(ni)("access_ctl_list_no"), mAccessCtlList) Then
                                                If mAccessCtlList.type = 0 And mAccessCtlList.status = 1 Then
                                                    '門禁卡號寫入讀卡機
                                                    If wsWeakControl.E05_SetAccessControlMachineCardContent(mAccessCtlList.ip_address, 1621, nCardSerial.ToString, Mid(access_card_no.Trim, 1, 5), Mid(access_card_no.Trim, 7, 5), "0", "1").bReturnFlag = False Then
                                                        adoConnection.Close()
                                                        adoConnection.Dispose()
                                                        adoConnection = Nothing
                                                        mReturn.returnstatus = 0
                                                        mReturn.returndescription = "門禁卡設定失敗"
                                                        Call WriteLogFile(smLogFilePath, "[C_10_SetRoomCard]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                                        Return JsonConvert.SerializeObject(mReturn)
                                                    End If
                                                End If
                                            Else
                                                adoConnection.Close()
                                                adoConnection.Dispose()
                                                adoConnection = Nothing
                                                mReturn.returnstatus = 0
                                                mReturn.returndescription = "無法取得門禁權限"
                                                Call WriteLogFile(smLogFilePath, "[C_10_SetRoomCard]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                                Return JsonConvert.SerializeObject(mReturn)
                                            End If
                                        Next
                                        adoConnection.Close()
                                        adoConnection.Dispose()
                                        adoConnection = Nothing
                                        mReturn.returnstatus = 1
                                        mReturn.returndescription = "門禁卡及房門卡設定完成"
                                        Call WriteLogFile(smLogFilePath, "[C_10_SetRoomCard]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                        Return JsonConvert.SerializeObject(mReturn)
                                    Else
                                        adoConnection.Close()
                                        adoConnection.Dispose()
                                        adoConnection = Nothing
                                        mReturn.returnstatus = 0
                                        mReturn.returndescription = "房門卡設定失敗"
                                        Call WriteLogFile(smLogFilePath, "[C_10_SetRoomCard]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                        Return JsonConvert.SerializeObject(mReturn)
                                    End If
                                Else
                                    mReturn.returnstatus = 0
                                    mReturn.returndescription = "房門卡設定失敗"
                                    Call WriteLogFile(smLogFilePath, "[C_10_SetRoomCard]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                    Return JsonConvert.SerializeObject(mReturn)
                                End If
                            Next
                        End If
                    End If
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[C_10_SetRoomCard]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            End If
            mReturn.returnstatus = 0
            mReturn.returndescription = "媽媽房卡設定異常"
            Call WriteLogFile(smLogFilePath, "[C_10_SetRoomCard]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
            Return JsonConvert.SerializeObject(mReturn)
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_10_SetRoomCard]" & "[Exception] :" & "access_card_no:" & access_card_no & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "媽媽房卡設定異常 :" & ex.Message
            mReturn.returndescription = "媽媽房卡設定異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="出住設定")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_10A_SetCheck_Out(room_no As String, id_card_no As String, check_in_t As String, employee_number As String) As String
        '出住設定設定
        Dim mReturn As New GetReturnSatusModel
        Dim sSql As String = ""
        Dim bFlag As Boolean
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_10A_SetCheck_Out]" & "step1." & "[Input] :" & "room_no:" & room_no & ";" & "id_card_no:" & id_card_no & ";" & "check_in_t:" & check_in_t & ";" & "employee_number:" & employee_number)

            If String.IsNullOrEmpty(room_no) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                Call WriteLogFile(smLogFilePath, "[C_10A_SetCheck_Out]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            If String.IsNullOrEmpty(id_card_no) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號"
                Call WriteLogFile(smLogFilePath, "[C_10A_SetCheck_Out]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            If String.IsNullOrEmpty(check_in_t) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "入住起日錯誤，請輸入入住起日"
                Call WriteLogFile(smLogFilePath, "[C_10A_SetCheck_Out]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            If String.IsNullOrEmpty(employee_number) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "查無操作員工工號"
                Call WriteLogFile(smLogFilePath, "[C_10A_SetCheck_Out]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '取得媽媽資料
                Dim mMamaData As New customer_mama_t
                If GetCustomerMamaById(adoConnection, id_card_no, check_in_t, mMamaData) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無入住資料"
                    Call WriteLogFile(smLogFilePath, "[C_10A_SetCheck_Out]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得員工資料
                Dim mEmp As New employee_t
                If GetEmployeeData(adoConnection, employee_number, "", mEmp) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號"
                    Call WriteLogFile(smLogFilePath, "[C_10A_SetCheck_Out]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                Dim mRoom As New room_list_t
                If GetRoom(adoConnection, room_no, mRoom) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                    Call WriteLogFile(smLogFilePath, "[C_10A_SetCheck_Out]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '進行房卡設定
                '變更陪住資訊
                sSql = "SELECT * FROM customer_companion_t WHERE customer_mama_no=" & mMamaData.no
                Dim adoDaCompanion As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsCompanion As New DataSet
                Dim adoDataRowCompanion As DataRow
                Dim adoCbCompanion As New MySqlConnector.MySqlCommandBuilder(adoDaCompanion)
                adoDaCompanion.Fill(adoDsCompanion, "customer_companion_t")
                Dim CompanionCnt As Long = adoDsCompanion.Tables("customer_companion_t").Rows.Count
                If CompanionCnt = 0 Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無媽媽及陪住者資料"
                    Call WriteLogFile(smLogFilePath, "[C_10A_SetCheck_Out]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    For ni = 0 To CompanionCnt - 1
                        If smForeignMode <> "DEV" Then
                            '進行房卡設定
                            Call SetCheckOutRoomCard(adoDsCompanion.Tables("customer_companion_t").Rows(ni)("access_card_no"))
                        End If
                    Next
                    For ni = 0 To CompanionCnt - 1
                        '變更陪住資訊
                        adoDaCompanion.UpdateCommand = adoCbCompanion.GetUpdateCommand
                        adoDataRowCompanion = adoDsCompanion.Tables("customer_companion_t").Rows(ni)
                        adoDataRowCompanion("check_out_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanion("access_card_status") = 0
                        adoDataRowCompanion("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanion("employee_num") = mEmp.no
                        adoDaCompanion.Update(adoDsCompanion.Tables("customer_companion_t"))
                        adoDsCompanion.Tables("customer_companion_t").AcceptChanges()
                    Next
                    '變更住房資訊
                    sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =" & mRoom.no & " AND id_card_no='" & id_card_no & "' AND check_in_t like '" & check_in_t & "%'"
                    Dim adoDaCustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCustomer As New DataSet
                    Dim adoDataRowCustomer As DataRow
                    Dim adoCbCustomer As New MySqlConnector.MySqlCommandBuilder(adoDaCustomer)
                    adoDaCustomer.Fill(adoDsCustomer, "customer_mama_t")
                    adoDaCustomer.UpdateCommand = adoCbCustomer.GetUpdateCommand
                    adoDataRowCustomer = adoDsCustomer.Tables("customer_mama_t").Rows(0)
                    adoDataRowCustomer("check_out_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowCustomer("stay_in_a_hotel") = 3
                    adoDataRowCustomer("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDaCustomer.Update(adoDsCustomer.Tables("customer_mama_t"))
                    adoDsCustomer.Tables("customer_mama_t").AcceptChanges()
                    Dim sUrl As String = ""
                    If smForeignMode <> "DEV" Then
                        Call SetUrl(smForeignUrl, mMamaData.id_card_no, adoDsCustomer.Tables("customer_mama_t").Rows(0)("app_url"), adoDsCustomer.Tables("customer_mama_t").Rows(0)("qrcode_url"), "invalid", sUrl)
                    End If

                    '變更房間狀態 2 空房
                    Dim sUpdateSql As String = ""
                    Dim adoTraUpateCommand As New MySqlConnector.MySqlCommand
                    adoTraUpateCommand.Connection = adoConnection
                    adoTraUpateCommand.CommandTimeout = 0
                    Dim mLightSet As New light_setting_t
                    bFlag = GetLightSettingByCode(adoConnection, 1, mLightSet)
                    Dim nStatus1_no As Int32 = mLightSet.no
                    bFlag = GetLightSettingByCode(adoConnection, 2, mLightSet)
                    '設定燈號
                    Dim mRoomLightSet As New room_light_setting_t
                    bFlag = GetRoomLightSet(adoConnection, mRoom.no, mRoomLightSet)
                    Call wsWeakControl.A01_SetDoorlight(mRoomLightSet.ip_address, mLightSet.r, mLightSet.g, mLightSet.b, 50)
                    Dim nStatus2_no As Int32 = mLightSet.no
                    bFlag = GetLightSettingByCode(adoConnection, 8, mLightSet)
                    Dim nStatus8_no As Int32 = mLightSet.no
                    sUpdateSql = "UPDATE room_light_setting_t SET status=0 WHERE room_list_no =" & mRoom.no & " AND light_setting_no <> " & nStatus2_no
                    adoTraUpateCommand.CommandText = sUpdateSql
                    adoTraUpateCommand.ExecuteNonQuery()
                    sUpdateSql = "UPDATE room_light_setting_t SET status=1 WHERE room_list_no =" & mRoom.no & " AND light_setting_no = " & nStatus2_no
                    adoTraUpateCommand.CommandText = sUpdateSql
                    adoTraUpateCommand.ExecuteNonQuery()
                    '新增備註資料
                    sSql = "SELECT * FROM desc_customer_mama_t WHERE no = 0"
                    Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsDesc As New DataSet
                    Dim adoDataRowDesc As DataRow
                    Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                    adoDaDesc.Fill(adoDsDesc, "desc_customer_mama_t")
                    adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                    adoDataRowDesc = adoDsDesc.Tables("desc_customer_mama_t").NewRow
                    adoDataRowDesc("description") = "立即出住;" & "取消APP及寶寶視訊,前端回傳LOG:" & sUrl
                    adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowDesc("customer_mama_no") = mMamaData.no
                    adoDataRowDesc("employee_num") = mEmp.no
                    adoDsDesc.Tables("desc_customer_mama_t").Rows.Add(adoDataRowDesc)
                    adoDaDesc.Update(adoDsDesc.Tables("desc_customer_mama_t"))
                    adoDsDesc.Tables("desc_customer_mama_t").AcceptChanges()
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 1
                    mReturn.returndescription = "出住設定完成"
                    Call WriteLogFile(smLogFilePath, "[C_10A_SetCheck_Out]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 0
                mReturn.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[C_10A_SetCheck_Out]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_10A_SetCheck_Out]" & "[Exception] :" & "room_no:" & room_no & ";" & "id_card_no:" & id_card_no & ";" & "check_in_t:" & check_in_t & ";" & "employee_number:" & employee_number & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "出住設定異常 :" & ex.Message
            mReturn.returndescription = "出住設定異常 : 請聯絡維護工程師"
            Call WriteLogFile(smLogFilePath, "[C_10A_SetCheck_Out]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
            Return JsonConvert.SerializeObject(mReturn)
        End Try

    End Function
    <WebMethod(Description:="取得寶寶鏡頭下拉選單")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_10B_GetBabyCameraList() As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mBabyCameraList As New GetBabyCameraListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_10B_GetBabyCameraList]" & "step1." & "[Input] :" & "NULL")

            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                sSql = "SELECT ct.no, ct.area_desc FROM camera_group_t cgt INNER JOIN camera_t ct ON ( cgt.no = ct.camera_group_no  ) WHERE cgt.no=4 order by ct.no"
                Dim adoBc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoBcDataSet As New DataSet
                Dim nBcCount As Int32
                adoBc.Fill(adoBcDataSet, "camera_t")
                nBcCount = adoBcDataSet.Tables("camera_t").Rows.Count
                Dim mBclst As New List(Of CameraListModel)
                For ni = 0 To nBcCount - 1
                    mBclst.Add(New CameraListModel() With {
                                   .no = adoBcDataSet.Tables("camera_t").Rows(ni)("no"),
                                   .name = adoBcDataSet.Tables("camera_t").Rows(ni)("area_desc")
                                   })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mBabyCameraList.returnstatus = 1
                mBabyCameraList.returndescription = "成功"
                mBabyCameraList.cameralist = mBclst
                Call WriteLogFile(smLogFilePath, "[C_10B_GetBabyCameraList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyCameraList))
                Return JsonConvert.SerializeObject(mBabyCameraList)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mBabyCameraList.returnstatus = 0
                mBabyCameraList.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[C_10B_GetBabyCameraList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyCameraList))
                Return JsonConvert.SerializeObject(mBabyCameraList)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_10B_GetBabyCameraList]" & "[Exception] :" & "NULL" & ";" & ex.Message)
            mBabyCameraList.returnstatus = 0
            'mBabyCameraList.returndescription = "取得寶寶鏡頭下拉選單異常 :" & ex.Message
            mBabyCameraList.returndescription = "取得寶寶鏡頭下拉選單異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mBabyCameraList)
        End Try

    End Function
    <WebMethod(Description:="換房設定")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_10C_SetRoomChange(mama_id As String, old_room_no As String, new_room_no As String, employee_number As String) As String
        '出住設定設定
        Dim mReturn As New GetReturnSatusModel
        Dim sSql As String = ""
        Dim bFlag As Boolean
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step1." & "[Input] :" & "mama_id:" & mama_id & ";" & "old_room_no:" & old_room_no & ";" & "new_room_no:" & new_room_no & ";" & "employee_number:" & employee_number)
            If String.IsNullOrEmpty(old_room_no) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "舊房間號碼錯誤，請輸入舊房間號碼"
                Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            If String.IsNullOrEmpty(new_room_no) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "新房間號碼錯誤，請輸入新房間號碼"
                Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            If String.IsNullOrEmpty(mama_id) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號"
                Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If

            If String.IsNullOrEmpty(employee_number) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "查無操作員工工號"
                Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '取得員工資料
                Dim mEmp As New employee_t
                If GetEmployeeData(adoConnection, employee_number, "", mEmp) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號"
                    Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                Dim mOldRoom As New room_list_t
                If GetRoom(adoConnection, old_room_no, mOldRoom) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "舊房間號碼錯誤，請輸入舊房間號碼"
                    Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                Dim mNewRoom As New room_list_t
                If GetRoom(adoConnection, new_room_no, mNewRoom) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "新房間號碼錯誤，請輸入新房間號碼"
                    Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得媽媽資料
                Dim mMamaData As New customer_mama_t
                If GetCustomerMamaByDate(adoConnection, mOldRoom.no, mama_id, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"), mMamaData) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無入住資料"
                    Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '判斷房間是否可以訂房
                Dim nRoomCnt As Int32 = 0
                If ChkRoomLiveCnt(mNewRoom.no, DateTime.Now.ToString("yyyy-MM-dd"), mMamaData.check_out_t, nRoomCnt) Then
                    If nRoomCnt > 0 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "換房失敗：" & mNewRoom.room_no & "房:" & "已有訂房!!"
                        Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "換房失敗：請重新操作"
                    Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                Dim sCustomerReturn As String = ""
                '陪住資訊
                sSql = "SELECT * FROM customer_companion_t WHERE customer_mama_no=" & mMamaData.no
                Dim adoDaCompanion As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsCompanion As New DataSet
                Dim adoDataRowCompanion As DataRow
                Dim adoCbCompanion As New MySqlConnector.MySqlCommandBuilder(adoDaCompanion)
                adoDaCompanion.Fill(adoDsCompanion, "customer_companion_t")
                Dim CompanionCnt As Long = adoDsCompanion.Tables("customer_companion_t").Rows.Count
                If CompanionCnt = 0 Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無媽媽及陪住者資料"
                    Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    '新增住房
                    sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =0"
                    Dim adoDaCustomerA As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCustomerA As New DataSet
                    Dim adoDataRowCustomerA As DataRow
                    Dim adoCbCustomerA As New MySqlConnector.MySqlCommandBuilder(adoDaCustomerA)
                    adoDaCustomerA.Fill(adoDsCustomerA, "customer_mama_t")
                    Dim sApp_url As String = ""
                    Dim sArcode_url As String = ""
                    sApp_url = "http://" & smAppDomain & "/APP/Index?"
                    sArcode_url = "http://" & smBabyDomain & "/APP/password?"
                    sApp_url = sApp_url & "roomno=" + encode(new_room_no) + "&mama=" + encode(mama_id)
                    sArcode_url = sArcode_url & "mama=" + encode(mama_id)
                    adoDaCustomerA.InsertCommand = adoCbCustomerA.GetInsertCommand()
                    adoDataRowCustomerA = adoDsCustomerA.Tables("customer_mama_t").NewRow
                    adoDataRowCustomerA("room_list_no") = mNewRoom.no
                    adoDataRowCustomerA("id_card_no") = mama_id
                    adoDataRowCustomerA("name") = mMamaData.name
                    'adoDataRowCustomerA("check_in_t") = DateTime.Now.ToString("yyyy-MM-dd") & " 00:00:00"
                    adoDataRowCustomerA("check_in_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowCustomerA("check_out_t") = mMamaData.check_out_t
                    adoDataRowCustomerA("pregnancy_type") = mMamaData.pregnancy_type
                    adoDataRowCustomerA("app_url") = sApp_url
                    adoDataRowCustomerA("qrcode_url") = sArcode_url
                    adoDataRowCustomerA("stay_in_a_hotel") = 1
                    adoDataRowCustomerA("change_room_t") = "1911-01-01"
                    adoDataRowCustomerA("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowCustomerA("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowCustomerA("authcode") = mMamaData.authcode
                    adoDsCustomerA.Tables("customer_mama_t").Rows.Add(adoDataRowCustomerA)
                    adoDaCustomerA.Update(adoDsCustomerA.Tables("customer_mama_t"))
                    adoDsCustomerA.Tables("customer_mama_t").AcceptChanges()
                    ''SAM 2022/8/9 新增入住燈號控制
                    ''變更房間狀態 1 入住
                    'Dim sUpdateRoomSql As String = ""
                    'Dim bFlagRoom As Boolean
                    'Dim adoTraUpateRoomCommand As New MySqlConnector.MySqlCommand
                    'adoTraUpateRoomCommand.Connection = adoConnection
                    'adoTraUpateRoomCommand.CommandTimeout = 0
                    'Dim mLightSet As New light_setting_t
                    'bFlagRoom = GetLightSettingByCode(adoConnection, 1, mLightSet)
                    'Dim nStatus1_no As Int32 = mLightSet.no
                    ''設定燈號
                    'Dim mRoomLightSet As New room_light_setting_t
                    'bFlagRoom = GetRoomLightSet(adoConnection, mNewRoom.no, mRoomLightSet)
                    'Call wsWeakControl.A01_SetDoorlight(mRoomLightSet.ip_address, mLightSet.r, mLightSet.g, mLightSet.b, 50)
                    'sUpdateRoomSql = "UPDATE room_light_setting_t SET status=0 WHERE room_list_no =" & mNewRoom.no & " AND light_setting_no <> " & nStatus1_no
                    'adoTraUpateRoomCommand.CommandText = sUpdateRoomSql
                    'adoTraUpateRoomCommand.ExecuteNonQuery()
                    'sUpdateRoomSql = "UPDATE room_light_setting_t SET status=1 WHERE room_list_no =" & mNewRoom.no & " AND light_setting_no = " & nStatus1_no
                    'adoTraUpateRoomCommand.CommandText = sUpdateRoomSql
                    'adoTraUpateRoomCommand.ExecuteNonQuery()

                    '回傳前端URL
                    If smForeignMode <> "DEV" Then
                        Call SetUrl(smForeignUrl, mama_id, sApp_url, sArcode_url, "valid", sCustomerReturn)
                    End If
                    '新增媽媽門禁資料
                    Dim mMaMaDataNew As New customer_mama_t
                    bFlag = GetCustomerMamaByIdRoom(adoConnection, mama_id, mNewRoom.no, mMaMaDataNew)
                    sSql = "SELECT * FROM customer_companion_t WHERE no=0"
                    Dim adoDaCompanionA As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCompanionA As New DataSet
                    Dim adoDataRowCompanionA As DataRow
                    Dim adoCbCompanionA As New MySqlConnector.MySqlCommandBuilder(adoDaCompanion)
                    adoDaCompanionA.Fill(adoDsCompanionA, "customer_companion_t")
                    adoDaCompanionA.InsertCommand = adoCbCompanionA.GetInsertCommand()
                    Dim newCheck_in_t As DateTime
                    Dim newCheck_out_t As DateTime
                    For ni = 0 To CompanionCnt - 1
                        adoDataRowCompanionA = adoDsCompanionA.Tables("customer_companion_t").NewRow
                        adoDataRowCompanionA("customer_mama_no") = mMaMaDataNew.no
                        adoDataRowCompanionA("room_list_no") = mNewRoom.no
                        adoDataRowCompanionA("id_card_no") = adoDsCompanion.Tables("customer_companion_t").Rows(ni)("id_card_no")
                        adoDataRowCompanionA("name") = adoDsCompanion.Tables("customer_companion_t").Rows(ni)("name")
                        newCheck_in_t = adoDsCompanion.Tables("customer_companion_t").Rows(ni)("check_in_t")
                        newCheck_out_t = adoDsCompanion.Tables("customer_companion_t").Rows(ni)("check_out_t")
                        'adoDataRowCompanionA("check_in_t") = DateTime.Now.ToString("yyyy-MM-dd") & " 00:00:00"
                        adoDataRowCompanionA("check_in_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanionA("check_out_t") = newCheck_out_t.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanionA("phone") = adoDsCompanion.Tables("customer_companion_t").Rows(ni)("phone")
                        adoDataRowCompanionA("relationship") = adoDsCompanion.Tables("customer_companion_t").Rows(ni)("relationship")
                        adoDataRowCompanionA("move_in") = 1
                        adoDataRowCompanionA("access_card_no") = adoDsCompanion.Tables("customer_companion_t").Rows(ni)("access_card_no")
                        adoDataRowCompanionA("access_card_status") = 0
                        adoDataRowCompanionA("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanionA("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanionA("employee_num") = mEmp.no
                        adoDataRowCompanionA("card_serial_num") = Getin_ser("ACC")
                        adoDsCompanionA.Tables("customer_companion_t").Rows.Add(adoDataRowCompanionA)
                        adoDaCompanionA.Update(adoDsCompanionA.Tables("customer_companion_t"))
                        adoDsCompanionA.Tables("customer_companion_t").AcceptChanges()
                    Next
                    '變更住房
                    For ni = 0 To CompanionCnt - 1
                        '變更陪住資訊
                        adoDaCompanion.UpdateCommand = adoCbCompanion.GetUpdateCommand
                        adoDataRowCompanion = adoDsCompanion.Tables("customer_companion_t").Rows(ni)
                        'adoDataRowCompanion("check_out_t") = DateTime.Now.ToString("yyyy-MM-dd") & " 14:59:00"
                        adoDataRowCompanion("check_out_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanion("access_card_status") = 0
                        adoDataRowCompanion("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCompanion("employee_num") = mEmp.no
                        adoDaCompanion.Update(adoDsCompanion.Tables("customer_companion_t"))
                        adoDsCompanion.Tables("customer_companion_t").AcceptChanges()
                    Next
                    '變更住房資訊
                    sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =" & mOldRoom.no & " AND id_card_no='" & mama_id & "' AND check_in_t like '" & mMamaData.check_in_t.ToString("yyyy-MM-dd") & "%'"
                    Dim adoDaCustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCustomer As New DataSet
                    Dim adoDataRowCustomer As DataRow
                    Dim adoCbCustomer As New MySqlConnector.MySqlCommandBuilder(adoDaCustomer)
                    adoDaCustomer.Fill(adoDsCustomer, "customer_mama_t")
                    adoDaCustomer.UpdateCommand = adoCbCustomer.GetUpdateCommand
                    adoDataRowCustomer = adoDsCustomer.Tables("customer_mama_t").Rows(0)
                    'adoDataRowCustomer("check_out_t") = DateTime.Now.ToString("yyyy-MM-dd") & " 14:59:00"
                    adoDataRowCustomer("check_out_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowCustomer("stay_in_a_hotel") = 4
                    adoDataRowCustomer("change_room_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowCustomer("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDaCustomer.Update(adoDsCustomer.Tables("customer_mama_t"))
                    adoDsCustomer.Tables("customer_mama_t").AcceptChanges()
                    ''SAM 2022/8/9 新增入住燈號控制
                    ''變更房間狀態 2空房
                    'Dim sUpdateRoom2Sql As String = ""
                    'Dim bFlagRoom2 As Boolean
                    'Dim adoTraUpateRoomCommand2 As New MySqlConnector.MySqlCommand
                    'adoTraUpateRoomCommand2.Connection = adoConnection
                    'adoTraUpateRoomCommand2.CommandTimeout = 0
                    'Dim mLightSet2 As New light_setting_t
                    'bFlagRoom2 = GetLightSettingByCode(adoConnection, 2, mLightSet2)
                    'Dim nStatus2_no As Int32 = mLightSet2.no
                    ''設定燈號
                    'Dim mRoomLightSet2 As New room_light_setting_t
                    'bFlagRoom = GetRoomLightSet(adoConnection, mOldRoom.no, mRoomLightSet2)
                    'Call wsWeakControl.A01_SetDoorlight(mRoomLightSet2.ip_address, mLightSet2.r, mLightSet2.g, mLightSet2.b, 50)
                    'sUpdateRoom2Sql = "UPDATE room_light_setting_t SET status=0 WHERE room_list_no =" & mOldRoom.no & " AND light_setting_no <> " & nStatus2_no
                    'adoTraUpateRoomCommand2.CommandText = sUpdateRoom2Sql
                    'adoTraUpateRoomCommand2.ExecuteNonQuery()
                    'sUpdateRoom2Sql = "UPDATE room_light_setting_t SET status=1 WHERE room_list_no =" & mOldRoom.no & " AND light_setting_no = " & nStatus2_no
                    'adoTraUpateRoomCommand2.CommandText = sUpdateRoom2Sql
                    'adoTraUpateRoomCommand2.ExecuteNonQuery()

                    '變更寶寶資料
                    Dim sUpdateSql As String = ""
                    Dim adoTraUpateCommand As New MySqlConnector.MySqlCommand
                    adoTraUpateCommand.Connection = adoConnection
                    adoTraUpateCommand.CommandTimeout = 0
                    sUpdateSql = "UPDATE customer_baby_t SET customer_mama_no=" & mMaMaDataNew.no & " WHERE customer_mama_no =" & mMamaData.no
                    adoTraUpateCommand.CommandText = sUpdateSql
                    adoTraUpateCommand.ExecuteNonQuery()
                End If
                '新增備註資料
                sSql = "SELECT * FROM desc_customer_mama_t WHERE no = 0"
                Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsDesc As New DataSet
                Dim adoDataRowDesc As DataRow
                Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                adoDaDesc.Fill(adoDsDesc, "desc_customer_mama_t")
                adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                adoDataRowDesc = adoDsDesc.Tables("desc_customer_mama_t").NewRow
                adoDataRowDesc("description") = "換房設定" & sCustomerReturn
                adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                adoDataRowDesc("customer_mama_no") = mMamaData.no
                adoDataRowDesc("employee_num") = mEmp.no
                adoDsDesc.Tables("desc_customer_mama_t").Rows.Add(adoDataRowDesc)
                adoDaDesc.Update(adoDsDesc.Tables("desc_customer_mama_t"))
                adoDsDesc.Tables("desc_customer_mama_t").AcceptChanges()
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 1
                mReturn.returndescription = "換房設定完成"
                Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 0
                mReturn.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_10C_SetRoomChange]" & "[Exception] :" & "mama_id:" & mama_id & ";" & "old_room_no:" & old_room_no & ";" & "new_room_no:" & new_room_no & ";" & "employee_number:" & employee_number & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "換房設定異常 :" & ex.Message
            mReturn.returndescription = "換房設定異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得APP連結及家屬連結網址")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function C_11_GetUrl(room_no As String, id_card_no As String, check_in_t As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mGetUrl As New GetUrlModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[C_11_GetUrl]" & "step1." & "[Input] :" & "room_no:" & room_no & ";" & "id_card_no:" & id_card_no & ";" & "check_in_t:" & check_in_t)

            If String.IsNullOrEmpty(room_no) Then
                mGetUrl.returnstatus = 0
                mGetUrl.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                Call WriteLogFile(smLogFilePath, "[C_11_GetUrl]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetUrl))
                Return JsonConvert.SerializeObject(mGetUrl)
            End If
            If String.IsNullOrEmpty(id_card_no) Then
                mGetUrl.returnstatus = 0
                mGetUrl.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號"
                Call WriteLogFile(smLogFilePath, "[C_11_GetUrl]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetUrl))
                Return JsonConvert.SerializeObject(mGetUrl)
            End If
            If String.IsNullOrEmpty(check_in_t) Then
                mGetUrl.returnstatus = 0
                mGetUrl.returndescription = "入住起日錯誤，請輸入入住起日"
                Call WriteLogFile(smLogFilePath, "[C_11_GetUrl]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetUrl))
                Return JsonConvert.SerializeObject(mGetUrl)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '取得房號
                Dim mRoom As New room_list_t
                If GetRoom(adoConnection, room_no, mRoom) Then
                    '取得媽媽入住資料
                    sSql = "SELECT * FROM customer_mama_t WHERE room_list_no=" & mRoom.no & " AND id_card_no='" & id_card_no & "' AND check_in_t like '" & check_in_t & "%'"
                    Dim adoCustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoCustomerDataSet As New DataSet
                    Dim nCustomerCount As Int32
                    adoCustomer.Fill(adoCustomerDataSet, "customer_mama_t")
                    nCustomerCount = adoCustomerDataSet.Tables("customer_mama_t").Rows.Count
                    If nCustomerCount = 0 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mGetUrl.returnstatus = 0
                        mGetUrl.returndescription = "查無入住資料"
                        Call WriteLogFile(smLogFilePath, "[C_11_GetUrl]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetUrl))
                        Return JsonConvert.SerializeObject(mGetUrl)
                    Else
                        mGetUrl.app_url = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("app_url")
                        mGetUrl.qrcode_url = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("qrcode_url")
                        mGetUrl.app_babycamera_url = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("qrcode_url")
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mGetUrl.returnstatus = 1
                        mGetUrl.returndescription = "成功"
                        Call WriteLogFile(smLogFilePath, "[C_11_GetUrl]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetUrl))
                        Return JsonConvert.SerializeObject(mGetUrl)
                    End If
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mGetUrl.returnstatus = 0
                    mGetUrl.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                    Call WriteLogFile(smLogFilePath, "[C_11_GetUrl]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetUrl))
                    Return JsonConvert.SerializeObject(mGetUrl)
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetUrl.returnstatus = 0
                mGetUrl.returndescription = "開啟資料庫失敗"
                Call WriteLogFile(smLogFilePath, "[C_11_GetUrl]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetUrl))
                Return JsonConvert.SerializeObject(mGetUrl)
            End If


        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[C_11_GetUrl]" & "[Exception] :" & "room_no:" & room_no & ";" & "id_card_no:" & id_card_no & ";" & "check_in_t:" & check_in_t & ";" & ex.Message)
            mGetUrl.returnstatus = 0
            'mGetUrl.returndescription = "取得APP連結及家屬連結網址異常 :" & ex.Message
            mGetUrl.returndescription = "取得APP連結及家屬連結網址異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetUrl)
        End Try
    End Function
    <WebMethod(Description:="取得樓層下拉選單")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function D_01A_GetFloorList() As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mFloorList As New GetFloorListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[D_01A_GetFloorList]" & "step1." & "[Input] :" & "NULL")
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                sSql = "SELECT no, floor FROM default_setting_t WHERE name='" & smAreaNmae & "'"
                Dim adoBc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoBcDataSet As New DataSet
                Dim nBcCount As Int32
                adoBc.Fill(adoBcDataSet, "default_setting_t")
                nBcCount = adoBcDataSet.Tables("default_setting_t").Rows.Count
                Dim mBclst As New List(Of FloorlistModel)
                For ni = 0 To nBcCount - 1
                    mBclst.Add(New FloorlistModel() With {
                                   .no = adoBcDataSet.Tables("default_setting_t").Rows(ni)("no"),
                                   .floor = adoBcDataSet.Tables("default_setting_t").Rows(ni)("floor")
                                   })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mFloorList.returnstatus = 1
                mFloorList.returndescription = "成功"
                mFloorList.floorlist = mBclst
                Call WriteLogFile(smLogFilePath, "[D_01A_GetFloorList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mFloorList))
                Return JsonConvert.SerializeObject(mFloorList)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mFloorList.returnstatus = 0
                mFloorList.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[D_01A_GetFloorList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mFloorList))
                Return JsonConvert.SerializeObject(mFloorList)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[D_01A_GetFloorList]" & "[Exception] :" & "NULL" & ";" & ex.Message)
            mFloorList.returnstatus = 0
            'mFloorList.returndescription = "取得樓層下拉選單異常 :" & ex.Message
            mFloorList.returndescription = "取得樓層下拉選單異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mFloorList)
        End Try

    End Function
    <WebMethod(Description:="取得公區讀卡機設定資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function D_01_GetAccessCtlList(floor As Int32, card_reader_name As String, type As Int32, ip_address As String) As String
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mAccessCtlList As New GetAccessCtlListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[D_01_GetAccessCtlList]" & "step1." & "[Input] :" & "floor:" & floor & ";" & "card_reader_name:" & card_reader_name & ";" & "type:" & type & ";" & "ip_address:" & ip_address)

            If String.IsNullOrEmpty(floor) And String.IsNullOrEmpty(card_reader_name) And String.IsNullOrEmpty(ip_address) Then
                mAccessCtlList.returnstatus = 0
                mAccessCtlList.returndescription = "查詢條件錯誤，請輸入查詢條件"
                Call WriteLogFile(smLogFilePath, "[D_01_GetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessCtlList))
                Return JsonConvert.SerializeObject(mAccessCtlList)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                If floor <> 0 Then
                    Dim mDef As New default_setting_t
                    If GetDefaultSettingByFloor(adoConnection, floor, mDef) Then
                        sSqlWhere = sSqlWhere & " AND default_setting_no=" & mDef.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mAccessCtlList.returnstatus = 0
                        mAccessCtlList.returndescription = "查無樓層資料"
                        Call WriteLogFile(smLogFilePath, "[D_01_GetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessCtlList))
                        Return JsonConvert.SerializeObject(mAccessCtlList)
                    End If
                End If
                If card_reader_name <> "" Then
                    sSqlWhere = sSqlWhere & " AND name like '%" & card_reader_name & "%'"
                End If
                If ip_address <> "" Then
                    sSqlWhere = sSqlWhere & " AND ip_address like '%" & ip_address & "%'"
                End If
                If type = 0 Then
                    sSqlWhere = sSqlWhere & " AND type=0"
                End If
                If type = 1 Then
                    sSqlWhere = sSqlWhere & " AND type=1"
                End If
                '取得門禁讀卡資料
                sSql = "SELECT * FROM access_ctl_list_t WHERE 0=0 " & sSqlWhere
                Dim adoAccCtl As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoAccCtlDataSet As New DataSet
                Dim nAccCtlCount As Int32
                adoAccCtl.Fill(adoAccCtlDataSet, "access_ctl_list_t")
                nAccCtlCount = adoAccCtlDataSet.Tables("access_ctl_list_t").Rows.Count
                Dim mAccCtllist As New List(Of AccessatlListModel)
                For ni = 0 To nAccCtlCount - 1
                    '寫入資料
                    Dim mNewDef As New default_setting_t
                    Dim bFlag As Boolean = GetDefaultSetting(adoConnection, adoAccCtlDataSet.Tables("access_ctl_list_t").Rows(ni)("default_setting_no"), mNewDef)
                    mAccCtllist.Add(New AccessatlListModel() With {
                                .card_reader_num = adoAccCtlDataSet.Tables("access_ctl_list_t").Rows(ni)("card_reader_num"),
                                .card_reader_name = adoAccCtlDataSet.Tables("access_ctl_list_t").Rows(ni)("name"),
                                .ip_address = adoAccCtlDataSet.Tables("access_ctl_list_t").Rows(ni)("ip_address"),
                                .type = adoAccCtlDataSet.Tables("access_ctl_list_t").Rows(ni)("type"),
                                .floor = mNewDef.floor,
                                .status = adoAccCtlDataSet.Tables("access_ctl_list_t").Rows(ni)("status"),
                                .door_status = adoAccCtlDataSet.Tables("access_ctl_list_t").Rows(ni)("door_status")
                                })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                '回傳JSON
                mAccessCtlList.returnstatus = 1
                mAccessCtlList.returndescription = "成功"
                mAccessCtlList.access_reader_cnt = nAccCtlCount
                mAccessCtlList.accessctlList = mAccCtllist
                Call WriteLogFile(smLogFilePath, "[D_01_GetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessCtlList))
                Return JsonConvert.SerializeObject(mAccessCtlList)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mAccessCtlList.returnstatus = 0
                mAccessCtlList.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[D_01_GetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessCtlList))
                Return JsonConvert.SerializeObject(mAccessCtlList)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[D_01_GetAccessCtlList]" & "[Exception] :" & "floor:" & floor & ";" & "card_reader_name:" & card_reader_name & ";" & "type:" & type & ";" & "ip_address:" & ip_address & ";" & ex.Message)
            mAccessCtlList.returnstatus = 0
            'mAccessCtlList.returndescription = "取得公區讀卡機設定資料異常 :" & ex.Message
            mAccessCtlList.returndescription = "取得公區讀卡機設定資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mAccessCtlList)
        End Try
    End Function
    <WebMethod(Description:="編輯公區讀卡機設定資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function D_02_SetAccessCtlList(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料"
                Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式"
                    Call WriteLogFile(smLogFilePath, "[D_03_GetAccessTap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得編輯資料
                Dim mSetAccessCtl As New SetAccessCtlListModel
                mSetAccessCtl.operatemode = objJoson("operatemode")
                mSetAccessCtl.card_reader_num = objJoson("card_reader_num")
                mSetAccessCtl.card_reader_name = objJoson("card_reader_name")
                mSetAccessCtl.ip_address = objJoson("ip_address")
                mSetAccessCtl.type = objJoson("type")
                mSetAccessCtl.floor = objJoson("floor")
                mSetAccessCtl.status = objJoson("status")
                mSetAccessCtl.employee_number = objJoson("employee_number")
                mSetAccessCtl.desc_access = objJoson("desc_access")
                If String.IsNullOrEmpty(mSetAccessCtl.floor) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "樓層錯誤，請輸入樓層資料"
                    Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If String.IsNullOrEmpty(mSetAccessCtl.status) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "設備啟用狀態錯誤，請輸入設備啟用狀態"
                    Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If String.IsNullOrEmpty(mSetAccessCtl.employee_number) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號"
                    Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                If mSetAccessCtl.operatemode = "U" Then
                    If String.IsNullOrEmpty(mSetAccessCtl.card_reader_num) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "讀卡機編號錯誤，請輸入讀卡機編號"
                        Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If
                If mSetAccessCtl.operatemode = "C" Then
                    If String.IsNullOrEmpty(mSetAccessCtl.card_reader_num) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "讀卡機編號錯誤，請輸入讀卡機編號"
                        Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetAccessCtl.card_reader_name) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "讀卡機名稱錯誤，請輸入讀卡機名稱"
                        Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetAccessCtl.ip_address) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "IP位址錯誤，請輸入IP位址"
                        Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetAccessCtl.type) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "讀卡機類型錯誤，請輸入讀卡機類型"
                        Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If

                End If
                '編輯資料
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim mEmp As New employee_t
                    If GetEmployeeData(adoConnection, mSetAccessCtl.employee_number, "", mEmp) = False Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無操作員工工號"
                        Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If mSetAccessCtl.operatemode = "C" Then
                        Dim mTemp As New access_ctl_list_t
                        If GetAccessCtlListData(adoConnection, mSetAccessCtl.card_reader_num, mTemp) Then
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "新增失敗：已有讀卡機資料，重複設定"
                            Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    End If
                    Dim sSql As String = ""
                    Dim mDef As New default_setting_t
                    If GetDefaultSettingByFloor(adoConnection, mSetAccessCtl.floor, mDef) Then
                        If mSetAccessCtl.operatemode = "C" Then
                            sSql = "SELECT * FROM access_ctl_list_t WHERE no=0"
                        ElseIf mSetAccessCtl.operatemode = "U" Then
                            sSql = "SELECT * FROM access_ctl_list_t WHERE card_reader_num ='" & mSetAccessCtl.card_reader_num & "'"
                        End If
                        Dim adoDaAccCtl As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsAccCtl As New DataSet
                        Dim adoDataRowAccCtl As DataRow
                        Dim adoCbAccCtl As New MySqlConnector.MySqlCommandBuilder(adoDaAccCtl)
                        adoDaAccCtl.Fill(adoDsAccCtl, "access_ctl_list_t")
                        Dim nAccCtlCnt As Long = adoDsAccCtl.Tables("access_ctl_list_t").Rows.Count
                        If nAccCtlCnt = 0 And mSetAccessCtl.operatemode = "U" Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "查無門禁讀卡資料"
                            Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                        If mSetAccessCtl.operatemode = "C" Then
                            '新增門禁讀卡資料
                            adoDaAccCtl.InsertCommand = adoCbAccCtl.GetInsertCommand()
                            adoDataRowAccCtl = adoDsAccCtl.Tables("access_ctl_list_t").NewRow
                            adoDataRowAccCtl("default_setting_no") = mDef.no
                            adoDataRowAccCtl("card_reader_num") = mSetAccessCtl.card_reader_num
                            adoDataRowAccCtl("name") = mSetAccessCtl.card_reader_name
                            adoDataRowAccCtl("ip_address") = mSetAccessCtl.ip_address
                            adoDataRowAccCtl("type") = mSetAccessCtl.type
                            adoDataRowAccCtl("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowAccCtl("status") = mSetAccessCtl.status
                            adoDataRowAccCtl("door_status") = 0
                            adoDsAccCtl.Tables("access_ctl_list_t").Rows.Add(adoDataRowAccCtl)
                            adoDaAccCtl.Update(adoDsAccCtl.Tables("access_ctl_list_t"))
                            adoDsAccCtl.Tables("access_ctl_list_t").AcceptChanges()
                        ElseIf mSetAccessCtl.operatemode = "U" Then
                            adoDaAccCtl.UpdateCommand = adoCbAccCtl.GetUpdateCommand
                            adoDataRowAccCtl = adoDsAccCtl.Tables("access_ctl_list_t").Rows(0)
                            adoDataRowAccCtl("default_setting_no") = mDef.no
                            If String.IsNullOrEmpty(mSetAccessCtl.card_reader_num) = False Then
                                adoDataRowAccCtl("card_reader_num") = mSetAccessCtl.card_reader_num
                            End If
                            If String.IsNullOrEmpty(mSetAccessCtl.card_reader_name) = False Then
                                adoDataRowAccCtl("name") = mSetAccessCtl.card_reader_name
                            End If
                            If String.IsNullOrEmpty(mSetAccessCtl.ip_address) = False Then
                                adoDataRowAccCtl("ip_address") = mSetAccessCtl.ip_address
                            End If
                            adoDataRowAccCtl("type") = mSetAccessCtl.type
                            adoDataRowAccCtl("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowAccCtl("status") = mSetAccessCtl.status
                            adoDataRowAccCtl("door_status") = 0
                            adoDaAccCtl.Update(adoDsAccCtl.Tables("access_ctl_list_t"))
                            adoDsAccCtl.Tables("access_ctl_list_t").AcceptChanges()
                        End If
                        Dim mAccess As New access_ctl_list_t
                        Dim bFlag As Boolean = GetAccessCtlListData(adoConnection, mSetAccessCtl.card_reader_num, mAccess)
                        '新增備註資料
                        sSql = "SELECT * FROM desc_access_ctl_list_t WHERE no = 0"
                        Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsDesc As New DataSet
                        Dim adoDataRowDesc As DataRow
                        Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                        adoDaDesc.Fill(adoDsDesc, "desc_access_ctl_list_t")
                        adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                        adoDataRowDesc = adoDsDesc.Tables("desc_access_ctl_list_t").NewRow
                        adoDataRowDesc("description") = mSetAccessCtl.desc_access
                        adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowDesc("access_ctl_list_no") = mAccess.no
                        adoDataRowDesc("employee_num") = mEmp.no
                        adoDsDesc.Tables("desc_access_ctl_list_t").Rows.Add(adoDataRowDesc)
                        adoDaDesc.Update(adoDsDesc.Tables("desc_access_ctl_list_t"))
                        adoDsDesc.Tables("desc_access_ctl_list_t").AcceptChanges()
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        If mSetAccessCtl.operatemode = "C" Then
                            mReturn.returnstatus = 1
                            mReturn.returndescription = "資料新增完成"
                        Else
                            mReturn.returnstatus = 1
                            mReturn.returndescription = "資料更新完成"
                        End If
                        Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無樓層資料"
                        Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                Else
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[D_02_SetAccessCtlList]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯公區讀卡機設定資料異常 :" & ex.Message
            mReturn.returndescription = "編輯公區讀卡機設定資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得所有讀卡機刷卡紀錄")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function D_03_GetAccessTap(employee_name As String, floor As Int32, card_reader_name As String, ip_address As String, satrtdatetime As String, enddatetime As String, cardnumfirst As String, cardnumsecond As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mAccessTap As New GetAccessTapModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[D_03_GetAccessTap]" & "step1." & "[Input] :" & "employee_name:" & employee_name & ";" & "floor:" & floor & ";" & "card_reader_name:" & card_reader_name & ";" & "ip_address:" & ip_address & ";" & "satrtdatetime:" & satrtdatetime & ";" & "enddatetime:" & enddatetime & ";" & "cardnumfirst:" & cardnumfirst & ";" & "cardnumsecond:" & cardnumsecond)
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                If floor <> 0 Then
                    Dim mDef As New default_setting_t
                    If GetDefaultSettingByFloor(adoConnection, floor, mDef) Then
                        sSqlWhere = sSqlWhere & " AND aclt.default_setting_no=" & mDef.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mAccessTap.returnstatus = 0
                        mAccessTap.returndescription = "查無樓層資料"
                        Call WriteLogFile(smLogFilePath, "[D_03_GetAccessTap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessTap))
                        Return JsonConvert.SerializeObject(mAccessTap)
                    End If
                End If
                If card_reader_name.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND aclt.name like '%" & card_reader_name & "%'"
                End If
                If ip_address.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND aclt.ip_address like '%" & ip_address & "%'"
                End If
                If satrtdatetime.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND actrt.created_t>='" & satrtdatetime & "'"
                End If
                If enddatetime.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND actrt.created_t<='" & enddatetime & "'"
                End If
                If cardnumfirst.Trim <> "" And cardnumsecond.Trim = "" Then
                    sSqlWhere = sSqlWhere & " AND actrt.access_card_no like '%" & cardnumfirst.Trim & "%'"
                ElseIf cardnumfirst.Trim = "" And cardnumsecond.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND actrt.access_card_no like '%" & cardnumsecond.Trim & "%'"
                ElseIf cardnumfirst.Trim = "" And cardnumsecond.Trim = "" Then
                    sSqlWhere = sSqlWhere & ""
                ElseIf cardnumfirst.Trim <> "" And cardnumsecond.Trim <> "" Then
                    If cardnumfirst.Trim.Length = 5 And cardnumsecond.Trim.Length = 5 Then
                        Dim sCardnum As String = cardnumfirst.Trim & ":" & cardnumsecond.Trim
                        sSqlWhere = sSqlWhere & " AND actrt.access_card_no='" & sCardnum & "'"
                    Else
                        sSqlWhere = sSqlWhere & ""
                    End If
                End If
                If String.IsNullOrEmpty(employee_name) = False Then
                    'employee_t 取得 like no 資料
                    sSql = "SELECT access_card_no FROM employee_t WHERE name like '%" & employee_name.Trim & "%'"
                    Dim adoEmp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoEmpDataSet As New DataSet
                    Dim nEmpCount As Int32
                    adoEmp.Fill(adoEmpDataSet, "employee_t")
                    nEmpCount = adoEmpDataSet.Tables("employee_t").Rows.Count
                    If nEmpCount = 0 Then
                        sSql = "SELECT access_card_no FROM customer_companion_t WHERE name like '%" & employee_name.Trim & "%'"
                        Dim adocustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adocustomerDataSet As New DataSet
                        Dim ncustomerCount As Int32
                        adocustomer.Fill(adocustomerDataSet, "customer_companion_t")
                        ncustomerCount = adocustomerDataSet.Tables("customer_companion_t").Rows.Count
                        If ncustomerCount = 0 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mAccessTap.returnstatus = 0
                            mAccessTap.returndescription = "查無資料"
                            Call WriteLogFile(smLogFilePath, "[D_03_GetAccessTap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessTap))
                            Return JsonConvert.SerializeObject(mAccessTap)
                        Else
                            Dim sTemp As String = ""
                            For ni = 0 To ncustomerCount - 1
                                If ni = ncustomerCount - 1 Then
                                    sTemp = sTemp & "'" & adocustomerDataSet.Tables("customer_companion_t").Rows(ni)("access_card_no") & "'"
                                Else
                                    sTemp = sTemp & "'" & adocustomerDataSet.Tables("customer_companion_t").Rows(ni)("access_card_no") & "'" & ","
                                End If
                            Next
                            sSqlWhere = sSqlWhere & " AND actrt.access_card_no in (" & sTemp & ")"
                        End If
                    Else
                        Dim sTemp As String = ""
                        For ni = 0 To nEmpCount - 1
                            If ni = nEmpCount - 1 Then
                                sTemp = sTemp & "'" & adoEmpDataSet.Tables("employee_t").Rows(ni)("access_card_no") & "'"
                            Else
                                sTemp = sTemp & "'" & adoEmpDataSet.Tables("employee_t").Rows(ni)("access_card_no") & "'" & ","
                            End If
                        Next
                        sSql = "SELECT access_card_no FROM customer_companion_t WHERE name like '%" & employee_name.Trim & "%'"
                        Dim adocustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adocustomerDataSet As New DataSet
                        Dim ncustomerCount As Int32
                        adocustomer.Fill(adocustomerDataSet, "customer_companion_t")
                        ncustomerCount = adocustomerDataSet.Tables("customer_companion_t").Rows.Count
                        If ncustomerCount <> 0 Then
                            For ni = 0 To ncustomerCount - 1
                                If ni = ncustomerCount - 1 Then
                                    sTemp = sTemp & "'" & adocustomerDataSet.Tables("customer_companion_t").Rows(ni)("access_card_no") & "'"
                                Else
                                    sTemp = sTemp & "'" & adocustomerDataSet.Tables("customer_companion_t").Rows(ni)("access_card_no") & "'" & ","
                                End If
                            Next
                        End If
                        sSqlWhere = sSqlWhere & " AND actrt.access_card_no in (" & sTemp & ")"
                    End If
                End If
                sSql = "SELECT actrt.created_t,actrt.access_card_no,actrt.employee_name,actrt.employee_sn,actrt.department_name,actrt.job_name,aclt .*
                            FROM access_ctl_list_t as aclt INNER JOIN access_ctl_tap_reccord_t as actrt 
                            ON ( aclt.ip_address = actrt.ip_address ) WHERE 0=0 " & sSqlWhere & " ORDER BY actrt.created_t LIMIT 500"
                Dim adoAccTap As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoAccTapDataSet As New DataSet
                Dim nAccTapCount As Int32
                adoAccTap.Fill(adoAccTapDataSet, "AccTap")
                nAccTapCount = adoAccTapDataSet.Tables("AccTap").Rows.Count
                Dim mAccTaplist As New List(Of AccesstaplistModel)
                For ni = 0 To nAccTapCount - 1
                    Dim mNewDef As New default_setting_t
                    Dim bFlag As Boolean
                    bFlag = GetDefaultSetting(adoConnection, adoAccTapDataSet.Tables("AccTap").Rows(ni)("default_setting_no"), mNewDef)
                    Dim dTemp As DateTime = adoAccTapDataSet.Tables("AccTap").Rows(ni)("created_t")
                    mAccTaplist.Add(New AccesstaplistModel() With {
                                            .created_t = dTemp.ToString("yyyy-MM-dd HH:mm:ss"),
                                            .floor = mNewDef.floor,
                                            .card_reader_num = adoAccTapDataSet.Tables("AccTap").Rows(ni)("card_reader_num"),
                                            .card_reader_name = adoAccTapDataSet.Tables("AccTap").Rows(ni)("name"),
                                            .access_card_no = adoAccTapDataSet.Tables("AccTap").Rows(ni)("access_card_no"),
                                            .ip_address = adoAccTapDataSet.Tables("AccTap").Rows(ni)("ip_address"),
                                            .employee_name = adoAccTapDataSet.Tables("AccTap").Rows(ni)("employee_name"),
                                            .employee_sn = adoAccTapDataSet.Tables("AccTap").Rows(ni)("employee_sn"),
                                            .department_name = adoAccTapDataSet.Tables("AccTap").Rows(ni)("department_name"),
                                            .job_name = adoAccTapDataSet.Tables("AccTap").Rows(ni)("job_name")
                                            })

                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                If nAccTapCount = 0 Then
                    mAccessTap.returnstatus = 0
                    mAccessTap.returndescription = "查無資料"
                Else
                    mAccessTap.returnstatus = 1
                    mAccessTap.returndescription = "成功"
                    mAccessTap.accesstaplist = mAccTaplist
                End If
                Call WriteLogFile(smLogFilePath, "[D_03_GetAccessTap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessTap))
                Return JsonConvert.SerializeObject(mAccessTap)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mAccessTap.returnstatus = 0
                mAccessTap.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[D_03_GetAccessTap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessTap))
                Return JsonConvert.SerializeObject(mAccessTap)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[D_03_GetAccessTap]" & "[Exception] :" & "employee_name:" & employee_name & ";" & "floor:" & floor & ";" & "card_reader_name:" & card_reader_name & ";" & "ip_address:" & ip_address & ";" & "satrtdatetime:" & satrtdatetime & ";" & "enddatetime:" & enddatetime & ";" & "cardnumfirst:" & cardnumfirst & ";" & "cardnumsecond:" & cardnumsecond & ";" & ex.Message)
            mAccessTap.returnstatus = 0
            'mAccessTap.returndescription = "取得所有讀卡機刷卡紀錄異常 :" & ex.Message
            mAccessTap.returndescription = "取得所有讀卡機刷卡紀錄異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mAccessTap)
        End Try
    End Function
    <WebMethod(Description:="取得所有讀卡機偵測紀錄")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function D_04_GetAccessDetect(floor As Int32, status As Int32, card_reader_name As String, ip_address As String, satrtdatetime As String, enddatetime As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mAccessDet As New GetAccessDetectModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[D_04_GetAccessDetect]" & "step1." & "[Input] :" & "floor:" & floor & ";" & "status:" & status & ";" & "card_reader_name:" & card_reader_name & ";" & "ip_address:" & ip_address & ";" & "satrtdatetime:" & satrtdatetime & ";" & "enddatetime:" & enddatetime)

            If String.IsNullOrEmpty(floor) And String.IsNullOrEmpty(status) And String.IsNullOrEmpty(card_reader_name) And String.IsNullOrEmpty(ip_address) And String.IsNullOrEmpty(satrtdatetime) And String.IsNullOrEmpty(satrtdatetime) Then
                mAccessDet.returnstatus = 0
                mAccessDet.returndescription = "查詢條件錯誤，請輸入查詢條件"
                Call WriteLogFile(smLogFilePath, "[D_04_GetAccessDetect]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessDet))
                Return JsonConvert.SerializeObject(mAccessDet)
            Else
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    If floor <> 0 Then
                        Dim mDef As New default_setting_t
                        If GetDefaultSettingByFloor(adoConnection, floor, mDef) Then
                            sSqlWhere = sSqlWhere & " AND aclt.default_setting_no=" & mDef.no
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mAccessDet.returnstatus = 0
                            mAccessDet.returndescription = "查無樓層資料"
                            Call WriteLogFile(smLogFilePath, "[D_04_GetAccessDetect]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessDet))
                            Return JsonConvert.SerializeObject(mAccessDet)
                        End If
                    End If
                    If status <> 2 Then
                        sSqlWhere = sSqlWhere & " AND acdrt.status =" & status
                    End If
                    If card_reader_name.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND aclt.name like '%" & card_reader_name & "%'"
                    End If
                    If ip_address.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND aclt.ip_address like '%" & ip_address & "%'"
                    End If
                    If satrtdatetime.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND acdrt.created_t>='" & satrtdatetime & "'"
                    End If
                    If enddatetime.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND acdrt.created_t<='" & enddatetime & "'"
                    End If
                    sSql = "SELECT acdrt.created_t,acdrt.status as dstatus,aclt .*
                            FROM access_ctl_list_t as aclt INNER JOIN access_ctl_detect_record_t as acdrt 
                            ON ( aclt.no = acdrt.access_ctl_list_no ) WHERE 0=0 " & sSqlWhere & " ORDER BY acdrt.created_t LIMIT 500"
                    Dim adoAccDet As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoAccDetDataSet As New DataSet
                    Dim nAccDetCount As Int32
                    adoAccDet.Fill(adoAccDetDataSet, "AccDet")
                    nAccDetCount = adoAccDetDataSet.Tables("AccDet").Rows.Count
                    Dim mAccDetlist As New List(Of AccessdetectlistModel)
                    For ni = 0 To nAccDetCount - 1
                        Dim mNewDef As New default_setting_t
                        Dim bFlag As Boolean
                        bFlag = GetDefaultSetting(adoConnection, adoAccDetDataSet.Tables("AccDet").Rows(ni)("default_setting_no"), mNewDef)
                        Dim dTemp As DateTime = adoAccDetDataSet.Tables("AccDet").Rows(ni)("created_t")
                        mAccDetlist.Add(New AccessdetectlistModel() With {
                                    .ip_address = adoAccDetDataSet.Tables("AccDet").Rows(ni)("ip_address"),
                                    .created_t = dTemp.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .floor = mNewDef.floor,
                                    .card_reader_num = adoAccDetDataSet.Tables("AccDet").Rows(ni)("card_reader_num"),
                                    .card_reader_name = adoAccDetDataSet.Tables("AccDet").Rows(ni)("name"),
                                    .status = adoAccDetDataSet.Tables("AccDet").Rows(ni)("dstatus")
                                    })
                    Next
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If nAccDetCount = 0 Then
                        mAccessDet.returnstatus = 0
                        mAccessDet.returndescription = "查無資料"
                    Else
                        mAccessDet.returnstatus = 1
                        mAccessDet.returndescription = "成功"
                        mAccessDet.accessdetectlist = mAccDetlist
                    End If
                    Call WriteLogFile(smLogFilePath, "[D_04_GetAccessDetect]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessDet))
                    Return JsonConvert.SerializeObject(mAccessDet)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mAccessDet.returnstatus = 0
                    mAccessDet.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[D_04_GetAccessDetect]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessDet))
                    Return JsonConvert.SerializeObject(mAccessDet)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[D_04_GetAccessDetect]" & "[Exception] :" & "floor:" & floor & ";" & "status:" & status & ";" & "card_reader_name:" & card_reader_name & ";" & "ip_address:" & ip_address & ";" & "satrtdatetime:" & satrtdatetime & ";" & "enddatetime:" & enddatetime & ";" & ex.Message)
            mAccessDet.returnstatus = 0
            'mAccessDet.returndescription = "取得所有讀卡機偵測紀錄異常 :" & ex.Message
            mAccessDet.returndescription = "取得所有讀卡機偵測紀錄異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mAccessDet)
        End Try
    End Function
    <WebMethod(Description:="取得考勤機考勤資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function D_05_GetAccessPunch(employee_name As String, employee_sn As String, floor As Int32, card_reader_name As String, satrtdatetime As String, enddatetime As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mAccessPunch As New GetAccessPunchModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[D_05_GetAccessPunch]" & "step1." & "[Input] :" & "employee_name:" & employee_name & ";" & "employee_sn:" & employee_sn & ";" & "floor:" & floor & ";" & "card_reader_name:" & card_reader_name & ";" & "satrtdatetime:" & satrtdatetime & ";" & "enddatetime:" & enddatetime)

            If String.IsNullOrEmpty(employee_name) And String.IsNullOrEmpty(employee_sn) And String.IsNullOrEmpty(floor) And String.IsNullOrEmpty(card_reader_name) And String.IsNullOrEmpty(satrtdatetime) And String.IsNullOrEmpty(satrtdatetime) Then
                mAccessPunch.returnstatus = 0
                mAccessPunch.returndescription = "查詢條件錯誤，請輸入查詢條件"
                Call WriteLogFile(smLogFilePath, "[D_05_GetAccessPunch]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessPunch))
                Return JsonConvert.SerializeObject(mAccessPunch)
            Else
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    If employee_sn.Trim <> "" Then
                        Dim mEmp As New employee_t
                        If GetEmployeeData(adoConnection, employee_sn, "", mEmp) Then
                            sSqlWhere = sSqlWhere & " AND actrt.access_card_no='" & mEmp.access_card_no.Trim & "'"
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mAccessPunch.returnstatus = 0
                            mAccessPunch.returndescription = "無法取得員工卡號"
                            Call WriteLogFile(smLogFilePath, "[D_05_GetAccessPunch]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessPunch))
                            Return JsonConvert.SerializeObject(mAccessPunch)
                        End If
                    End If
                    If floor <> 0 Then
                        Dim mDef As New default_setting_t
                        If GetDefaultSettingByFloor(adoConnection, floor, mDef) Then
                            sSqlWhere = sSqlWhere & " AND aclt.default_setting_no=" & mDef.no
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mAccessPunch.returnstatus = 0
                            mAccessPunch.returndescription = "查無樓層資料"
                            Call WriteLogFile(smLogFilePath, "[D_05_GetAccessPunch]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessPunch))
                            Return JsonConvert.SerializeObject(mAccessPunch)
                        End If
                    End If
                    Dim nDays As Int32 = DateDiff(DateInterval.Day, CDate(satrtdatetime), CDate(enddatetime))
                    If nDays >= 7 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mAccessPunch.returnstatus = 0
                        mAccessPunch.returndescription = "考勤查詢區間不可超過7日"
                        Call WriteLogFile(smLogFilePath, "[D_05_GetAccessPunch]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessPunch))
                        Return JsonConvert.SerializeObject(mAccessPunch)
                    End If
                    If card_reader_name.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND aclt.name like '%" & card_reader_name & "%'"
                    End If
                    If satrtdatetime.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND actrt.created_t>='" & satrtdatetime & "'"
                    End If
                    If enddatetime.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND actrt.created_t<='" & enddatetime & "'"
                    End If
                    If String.IsNullOrEmpty(employee_name) = False Then
                        'employee_t 取得 like no 資料
                        sSql = "SELECT access_card_no FROM employee_t WHERE name like '%" & employee_name.Trim & "%'"
                        Dim adoEmp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoEmpDataSet As New DataSet
                        Dim nEmpCount As Int32
                        adoEmp.Fill(adoEmpDataSet, "employee_t")
                        nEmpCount = adoEmpDataSet.Tables("employee_t").Rows.Count
                        If nEmpCount = 0 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mAccessPunch.returnstatus = 0
                            mAccessPunch.returndescription = "查無員工資料"
                            Call WriteLogFile(smLogFilePath, "[D_05_GetAccessPunch]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessPunch))
                            Return JsonConvert.SerializeObject(mAccessPunch)
                        Else
                            Dim sTemp As String = ""
                            For ni = 0 To nEmpCount - 1
                                If ni = nEmpCount - 1 Then
                                    sTemp = sTemp & "'" & adoEmpDataSet.Tables("employee_t").Rows(ni)("access_card_no") & "'"
                                Else
                                    sTemp = sTemp & "'" & adoEmpDataSet.Tables("employee_t").Rows(ni)("access_card_no") & "'" & ","
                                End If
                            Next
                            sSqlWhere = sSqlWhere & " AND actrt.access_card_no in (" & sTemp & ")"
                        End If
                    End If
                    sSql = "SELECT actrt.created_t,actrt.access_card_no,actrt.work_flag,aclt .*
                            FROM access_ctl_list_t as aclt INNER JOIN access_ctl_punch_in_record_t as actrt 
                            ON ( aclt.ip_address = actrt.ip_address ) WHERE 0=0 " & sSqlWhere & " ORDER BY actrt.created_t LIMIT 1000"
                    Dim adoAccPunch As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoAccPunchDataSet As New DataSet
                    Dim nAccPunchCount As Int32
                    adoAccPunch.Fill(adoAccPunchDataSet, "AccPunch")
                    nAccPunchCount = adoAccPunchDataSet.Tables("AccPunch").Rows.Count
                    Dim mAccPunchlist As New List(Of AccessPunchlistModel)
                    For ni = 0 To nAccPunchCount - 1
                        Dim mNewDef As New default_setting_t
                        Dim bFlag As Boolean
                        bFlag = GetDefaultSetting(adoConnection, adoAccPunchDataSet.Tables("AccPunch").Rows(ni)("default_setting_no"), mNewDef)
                        Dim mEmp As New employee_t
                        bFlag = GetEmployeeAcc(adoConnection, adoAccPunchDataSet.Tables("AccPunch").Rows(ni)("access_card_no"), mEmp)
                        Dim mEmpGrp As New emp_group_t
                        bFlag = GetEmp_group(adoConnection, mEmp.no, mEmpGrp)
                        Dim mDep As New department_t
                        bFlag = GetDepartment(adoConnection, mEmpGrp.department_no, mDep)
                        Dim mJob As New dep_job_title_t
                        bFlag = GetDepJobTitle(adoConnection, mEmpGrp.dep_job_title_no, mJob)
                        Dim dTemp As DateTime = adoAccPunchDataSet.Tables("AccPunch").Rows(ni)("created_t")
                        mAccPunchlist.Add(New AccessPunchlistModel() With {
                                            .created_t = dTemp.ToString("yyyy-MM-dd HH:mm:ss"),
                                            .work_flag = adoAccPunchDataSet.Tables("AccPunch").Rows(ni)("work_flag"),
                                            .floor = mNewDef.floor,
                                            .card_reader_num = adoAccPunchDataSet.Tables("AccPunch").Rows(ni)("card_reader_num"),
                                            .card_reader_name = adoAccPunchDataSet.Tables("AccPunch").Rows(ni)("name"),
                                            .access_card_no = adoAccPunchDataSet.Tables("AccPunch").Rows(ni)("access_card_no"),
                                            .ip_address = adoAccPunchDataSet.Tables("AccPunch").Rows(ni)("ip_address"),
                                            .employee_name = mEmp.name,
                                            .employee_sn = mEmp.employee_sn,
                                            .department_name = mDep.department_name,
                                            .job_name = mJob.job_name
                                            })
                    Next
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If nAccPunchCount = 0 Then
                        mAccessPunch.returnstatus = 0
                        mAccessPunch.returndescription = "查無資料"
                    Else
                        mAccessPunch.returnstatus = 1
                        mAccessPunch.returndescription = "成功"
                        mAccessPunch.accesspunchlist = mAccPunchlist
                    End If
                    Call WriteLogFile(smLogFilePath, "[D_05_GetAccessPunch]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessPunch))
                    Return JsonConvert.SerializeObject(mAccessPunch)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mAccessPunch.returnstatus = 0
                    mAccessPunch.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[D_05_GetAccessPunch]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccessPunch))
                    Return JsonConvert.SerializeObject(mAccessPunch)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[D_05_GetAccessPunch]" & "[Exception] :" & "employee_name:" & employee_name & ";" & "employee_sn:" & employee_sn & ";" & "floor:" & floor & ";" & "card_reader_name:" & card_reader_name & ";" & "satrtdatetime:" & satrtdatetime & ";" & "enddatetime:" & enddatetime & ";" & ex.Message)
            mAccessPunch.returnstatus = 0
            'mAccessPunch.returndescription = "取得考勤機考勤資料異常 :" & ex.Message
            mAccessPunch.returndescription = "取得考勤機考勤資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mAccessPunch)
        End Try
    End Function
    <WebMethod(Description:="讀卡機偵測")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function D_06_GetReaderDetect(ip_address As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mReaderDetect As New GetReaderDetectModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[D_06_GetReaderDetect]" & "step1." & "[Input] :" & "ip_address:" & ip_address)

            If String.IsNullOrEmpty(ip_address) Then
                mReaderDetect.returnstatus = 0
                mReaderDetect.returndescription = "IP位址錯誤，請輸入IP位址"
                Call WriteLogFile(smLogFilePath, "[D_06_GetReaderDetect]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderDetect))
                Return JsonConvert.SerializeObject(mReaderDetect)
            End If
            If ip_address.Trim <> "ALL" Then
                sSqlWhere = sSqlWhere & " AND ip_address='" & ip_address & "'"
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                sSql = "SELECT * FROM access_ctl_list_t WHERE 0=0 " & sSqlWhere
                Dim adoDaReader As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsReader As New DataSet
                Dim adoDataRowReader As DataRow
                Dim adoCbReader As New MySqlConnector.MySqlCommandBuilder(adoDaReader)
                adoDaReader.Fill(adoDsReader, "access_ctl_list_t")
                Dim nReaderCnt As Int32 = adoDsReader.Tables("access_ctl_list_t").Rows.Count
                Dim mReaderlist As New List(Of ReaderdetectlistModel)
                For ni = 0 To nReaderCnt - 1
                    '取得讀卡機狀態
                    Dim readerstatus As Int32 = 1
                    If wsWeakControl.E08_SetOntimeByPc(ip_address, 1621).bReturnFlag Then
                        readerstatus = 0 '成功
                    Else
                        readerstatus = 1 '失敗
                    End If
                    '取得開關門狀態
                    Dim doorstatus As Int32 = 0
                    '寫入狀態
                    adoDaReader.UpdateCommand = adoCbReader.GetUpdateCommand
                    adoDataRowReader = adoDsReader.Tables("access_ctl_list_t").Rows(ni)
                    If readerstatus = 1 Then
                        adoDataRowReader("status") = 2
                    End If
                    adoDataRowReader("door_status") = doorstatus
                    adoDaReader.Update(adoDsReader.Tables("access_ctl_list_t"))
                    adoDsReader.Tables("access_ctl_list_t").AcceptChanges()
                    mReaderlist.Add(New ReaderdetectlistModel() With {
                                    .ip_address = adoDataRowReader("ip_address"),
                                    .readerstatus = readerstatus,
                                    .doorstatus = doorstatus
                                    })
                    '寫入偵測紀錄
                    sSql = "SELECT * FROM access_ctl_detect_record_t WHERE no = 0"
                    Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsDesc As New DataSet
                    Dim adoDataRowDesc As DataRow
                    Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                    adoDaDesc.Fill(adoDsDesc, "access_ctl_detect_record_t")
                    adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                    adoDataRowDesc = adoDsDesc.Tables("access_ctl_detect_record_t").NewRow
                    adoDataRowDesc("access_ctl_list_no") = adoDsReader.Tables("access_ctl_list_t").Rows(ni)("no")
                    adoDataRowDesc("status") = readerstatus
                    adoDataRowDesc("created_t") = Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDsDesc.Tables("access_ctl_detect_record_t").Rows.Add(adoDataRowDesc)
                    adoDaDesc.Update(adoDsDesc.Tables("access_ctl_detect_record_t"))
                    adoDsDesc.Tables("access_ctl_detect_record_t").AcceptChanges()
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderDetect.returnstatus = 1
                mReaderDetect.returndescription = "偵測完成"
                mReaderDetect.readerdetectlist = mReaderlist
                Call WriteLogFile(smLogFilePath, "[D_06_GetReaderDetect]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderDetect))
                Return JsonConvert.SerializeObject(mReaderDetect)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderDetect.returnstatus = 0
                mReaderDetect.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[D_06_GetReaderDetect]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderDetect))
                Return JsonConvert.SerializeObject(mReaderDetect)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[D_06_GetReaderDetect]" & "[Exception] :" & "ip_address:" & ip_address & ";" & ex.Message)
            mReaderDetect.returnstatus = 0
            'mReaderDetect.returndescription = "讀卡機偵測異常 :" & ex.Message
            mReaderDetect.returndescription = "讀卡機偵測異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReaderDetect)
        End Try

    End Function
    <WebMethod(Description:="讀卡機開門")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function D_07_SetReaderOpen(ip_address As String) As String
        '變數宣告
        Dim sSql As String = "" 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mReaderOpen As New SetReaderOpenModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[D_07_SetReaderOpen]" & "step1." & "[Input] :" & "ip_address:" & ip_address)
            If String.IsNullOrEmpty(ip_address) Then
                mReaderOpen.returnstatus = 0
                mReaderOpen.returndescription = "IP位址錯誤，請輸入IP位址"
                Call WriteLogFile(smLogFilePath, "[D_07_SetReaderOpen]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            End If
            If wsWeakControl.E09_SetDoorOpen(ip_address, 1621).bReturnFlag Then
                mReaderOpen.returnstatus = 1
                mReaderOpen.returndescription = "遠端開門成功"
                Call WriteLogFile(smLogFilePath, "[D_07_SetReaderOpen]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            Else
                mReaderOpen.returnstatus = 0
                mReaderOpen.returndescription = "遠端開門異常"
                Call WriteLogFile(smLogFilePath, "[D_07_SetReaderOpen]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            End If

            'If OpenDb(adoConnection) Then '開啟資料庫
            '    sSql = "SELECT * FROM access_ctl_list_t WHERE 0=0 AND type=0 AND status=1  " & sSqlWhere
            '    Dim adoDaReader As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
            '    Dim adoDsReader As New DataSet
            '    Dim adoDataRowReader As DataRow
            '    Dim adoCbReader As New MySqlConnector.MySqlCommandBuilder(adoDaReader)
            '    adoDaReader.Fill(adoDsReader, "access_ctl_list_t")
            '    Dim nReaderCnt As Int32 = adoDsReader.Tables("access_ctl_list_t").Rows.Count
            '    Dim mReaderlist As New List(Of OpenstatuslistModel)
            '    For ni = 0 To nReaderCnt - 1
            '        '遠端開門
            '        'Call wsWeakControl.E09_SetDoorOpen(adoDsReader.Tables("access_ctl_list_t").Rows(ni)("ip_address"), 1621)
            '        'Call wsWeakControl.E05_SetAccessControlMachineCardContent(adoDsReader.Tables("access_ctl_list_t").Rows(ni)("ip_address"), 1621, "1999", "00000", "00000", "1967")
            '        'Dim doorstatus As Int32 = 1
            '        ''寫入狀態
            '        'adoDaReader.UpdateCommand = adoCbReader.GetUpdateCommand
            '        'adoDataRowReader = adoDsReader.Tables("access_ctl_list_t").Rows(ni)
            '        'adoDataRowReader("door_status") = doorstatus
            '        'adoDaReader.Update(adoDsReader.Tables("access_ctl_list_t"))
            '        'adoDsReader.Tables("access_ctl_list_t").AcceptChanges()
            '        'mReaderlist.Add(New OpenstatuslistModel() With {
            '        '                .ip_address = adoDataRowReader("ip_address"),
            '        '                .doorstatus = doorstatus
            '        '                })
            '    Next
            '    mReaderOpen.returnstatus = 1
            '    mReaderOpen.returndescription = "成功"
            '    mReaderOpen.openstatuslist = mReaderlist
            'Call WriteLogFile(smLogFilePath, "[D_07_SetReaderOpen]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
            '    Return JsonConvert.SerializeObject(mReaderOpen)
            'Else
            '    mReaderOpen.returnstatus = 0
            '    mReaderOpen.returndescription = "開啟資料庫失敗"
            'Call WriteLogFile(smLogFilePath, "[D_07_SetReaderOpen]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
            '    Return JsonConvert.SerializeObject(mReaderOpen)
            'End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[D_07_SetReaderOpen]" & "[Exception] :" & "ip_address:" & ip_address & ";" & ex.Message)
            mReaderOpen.returnstatus = 0
            'mReaderOpen.returndescription = "讀卡機開門異常 :" & ex.Message
            mReaderOpen.returndescription = "讀卡機開門異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReaderOpen)
        End Try
    End Function
    <WebMethod(Description:="取得CAMERA 設定資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function E_01_GetCamera(floor As Int32, camera_group_name As String, ip_address As String, area_desc As String, status As Int32) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetCamera As New GetCameraModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[E_01_GetCamera]" & "step1." & "[Input] :" & "floor:" & floor & ";" & "camera_group_name:" & camera_group_name & ";" & "ip_address:" & ip_address & ";" & "area_desc:" & area_desc & ";" & "status:" & status)
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                If floor <> 0 Then
                    Dim mDef As New default_setting_t
                    If GetDefaultSettingByFloor(adoConnection, floor, mDef) Then
                        sSqlWhere = sSqlWhere & " AND default_setting_no=" & mDef.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mGetCamera.returnstatus = 0
                        mGetCamera.returndescription = "查無樓層資料"
                        Call WriteLogFile(smLogFilePath, "[E_01_GetCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetCamera))
                        Return JsonConvert.SerializeObject(mGetCamera)
                    End If
                    If status = 0 Or status = 1 Then
                        sSqlWhere = sSqlWhere & " AND status=" & status
                    End If
                    If ip_address.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND ip_address='" & ip_address & "'"
                    End If
                    If area_desc.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND area_desc like '%" & area_desc & "%'"
                    End If
                Else
                    If status = 0 Or status = 1 Then
                        sSqlWhere = sSqlWhere & " AND status=" & status
                    End If
                    If ip_address.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND ip_address='" & ip_address & "'"
                    End If
                    If area_desc.Trim <> "" Then
                        sSqlWhere = sSqlWhere & " AND area_desc like '%" & area_desc & "%'"
                    End If
                End If
                If camera_group_name.Trim <> "" Then
                    sSql = "SELECT * FROM camera_group_t WHERE camera_group_name like '%" & camera_group_name & "%'"
                    Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDataSet As New DataSet
                    adoAdapter.Fill(adoDataSet, "TmpCode")
                    Dim nTemp As Int32 = adoDataSet.Tables("TmpCode").Rows.Count
                    Dim sSub As String = ""
                    If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                        For nk = 0 To adoDataSet.Tables("TmpCode").Rows.Count - 1
                            If nk = adoDataSet.Tables("TmpCode").Rows.Count - 1 Then
                                sSub = sSub & adoDataSet.Tables("TmpCode").Rows(nk)("no")
                            Else
                                sSub = sSub & adoDataSet.Tables("TmpCode").Rows(nk)("no") & ","
                            End If
                        Next
                    End If
                    sSqlWhere = sSqlWhere & " AND camera_group_no in (" & sSub & ")"
                End If
                sSql = "SELECT * FROM camera_t WHERE 0=0 " & sSqlWhere
                Dim adoCamera As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoCameraDataSet As New DataSet
                Dim nCameraCount As Int32
                adoCamera.Fill(adoCameraDataSet, "camera_t")
                nCameraCount = adoCameraDataSet.Tables("camera_t").Rows.Count
                Dim mCameralist As New List(Of Camera_listModel)
                For ni = 0 To nCameraCount - 1
                    '取得Camera 資料
                    Dim mNewDef As New default_setting_t
                    Dim bFlag As Boolean
                    bFlag = GetDefaultSetting(adoConnection, adoCameraDataSet.Tables("camera_t").Rows(ni)("default_setting_no"), mNewDef)
                    Dim mCamGrp As New camera_group_t
                    bFlag = GetCamera_group(adoConnection, adoCameraDataSet.Tables("camera_t").Rows(ni)("camera_group_no"), mCamGrp)
                    mCameralist.Add(New Camera_listModel() With {
                                .camera_no = adoCameraDataSet.Tables("camera_t").Rows(ni)("no"),
                                .floor = mNewDef.floor,
                                .ip_address = adoCameraDataSet.Tables("camera_t").Rows(ni)("ip_address"),
                                .area_desc = adoCameraDataSet.Tables("camera_t").Rows(ni)("area_desc"),
                                .status = adoCameraDataSet.Tables("camera_t").Rows(ni)("status"),
                                .camera_group_no = adoCameraDataSet.Tables("camera_t").Rows(ni)("camera_group_no"),
                                .camera_group_name = mCamGrp.camera_group_name
                                })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetCamera.returnstatus = 1
                mGetCamera.returndescription = "成功"
                mGetCamera.camera_list = mCameralist
                Call WriteLogFile(smLogFilePath, "[E_01_GetCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetCamera))
                Return JsonConvert.SerializeObject(mGetCamera)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetCamera.returnstatus = 0
                mGetCamera.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[E_01_GetCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetCamera))
                Return JsonConvert.SerializeObject(mGetCamera)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[E_01_GetCamera]" & "[Exception] :" & "floor:" & floor & ";" & "camera_group_name:" & camera_group_name & ";" & "ip_address:" & ip_address & ";" & "area_desc:" & area_desc & ";" & "status:" & status & ";" & ex.Message)
            mGetCamera.returnstatus = 0
            'mGetCamera.returndescription = "取得CAMERA 設定資料異常 :" & ex.Message
            mGetCamera.returndescription = "取得CAMERA 設定資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetCamera)
        End Try
    End Function
    <WebMethod(Description:="編輯CAMERA 設定資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function E_02_SetCamera(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[E_02_SetCamera]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料"
                Call WriteLogFile(smLogFilePath, "[E_02_SetCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式"
                    Call WriteLogFile(smLogFilePath, "[E_02_SetCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得編輯資料
                Dim mSetCamera As New SetCameraModel
                mSetCamera.operatemode = objJoson("operatemode")
                mSetCamera.floor = objJoson("floor")
                mSetCamera.camera_group_name = objJoson("camera_group_name")
                mSetCamera.ip_address = objJoson("ip_address")
                mSetCamera.area_desc = objJoson("area_desc")
                mSetCamera.status = objJoson("status")
                mSetCamera.desc_camera = objJoson("desc_camera")
                If mSetCamera.operatemode = "U" Then
                    If String.IsNullOrEmpty(mSetCamera.ip_address) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "IP位址錯誤，請輸入IP位址"
                        Call WriteLogFile(smLogFilePath, "[E_02_SetCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                Else
                    If String.IsNullOrEmpty(mSetCamera.camera_group_name) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "camera 群組名稱錯誤，請輸入camera 群組名稱"
                        Call WriteLogFile(smLogFilePath, "[E_02_SetCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetCamera.ip_address) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "IP位址錯誤，請輸入IP位址"
                        Call WriteLogFile(smLogFilePath, "[E_02_SetCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If String.IsNullOrEmpty(mSetCamera.area_desc) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "位置敘述錯誤，請輸入位置敘述"
                        Call WriteLogFile(smLogFilePath, "[E_02_SetCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If
                '編輯資料
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim sSql As String = ""
                    If mSetCamera.operatemode = "C" Then
                        sSql = "SELECT * FROM camera_t WHERE no=0"
                    ElseIf mSetCamera.operatemode = "U" Then
                        sSql = "SELECT * FROM camera_t WHERE ip_address ='" & mSetCamera.ip_address & "'"
                    End If
                    Dim adoDaCamera As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCamera As New DataSet
                    Dim adoDataRowCamera As DataRow
                    Dim adoCbCamera As New MySqlConnector.MySqlCommandBuilder(adoDaCamera)
                    adoDaCamera.Fill(adoDsCamera, "camera_t")
                    Dim nCameraCnt As Long = adoDsCamera.Tables("camera_t").Rows.Count
                    If nCameraCnt = 0 And mSetCamera.operatemode = "U" Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無監視器資料"
                        Call WriteLogFile(smLogFilePath, "[E_02_SetCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    Dim mCamera_group As New camera_group_t
                    Dim bFlag As Boolean
                    bFlag = GetCamera_group(adoConnection, mSetCamera.camera_group_name, mCamera_group)
                    sSql = "SELECT * FROM camera_t WHERE camera_group_no =" & mCamera_group.no
                    Dim adoDaCnt As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCnt As New DataSet
                    Dim adoCbCnt As New MySqlConnector.MySqlCommandBuilder(adoDaCamera)
                    adoDaCnt.Fill(adoDsCamera, "camera_g")
                    Dim nGrpCnt As Long = adoDsCamera.Tables("camera_g").Rows.Count
                    If nGrpCnt >= 8 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "該群組已有8組鏡頭請重新選擇群組"
                        Call WriteLogFile(smLogFilePath, "[E_02_SetCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    Dim mDef As New default_setting_t
                    GetDefaultSettingByFloor(adoConnection, mSetCamera.floor, mDef)
                    If mSetCamera.operatemode = "C" Then
                        adoDaCamera.InsertCommand = adoCbCamera.GetInsertCommand()
                        adoDataRowCamera = adoDsCamera.Tables("camera_t").NewRow
                        adoDataRowCamera("default_setting_no") = mDef.no
                        adoDataRowCamera("camera_group_no") = mCamera_group.no
                        adoDataRowCamera("status") = mSetCamera.status
                        adoDataRowCamera("area_desc") = mSetCamera.area_desc
                        adoDataRowCamera("ip_address") = mSetCamera.ip_address
                        adoDataRowCamera("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowCamera("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDsCamera.Tables("camera_t").Rows.Add(adoDataRowCamera)
                        adoDaCamera.Update(adoDsCamera.Tables("camera_t"))
                        adoDsCamera.Tables("camera_t").AcceptChanges()
                    ElseIf mSetCamera.operatemode = "U" Then
                        adoDaCamera.UpdateCommand = adoCbCamera.GetUpdateCommand
                        adoDataRowCamera = adoDsCamera.Tables("camera_t").Rows(0)
                        adoDataRowCamera("default_setting_no") = mDef.no
                        If mSetCamera.camera_group_name.Trim <> "" Then
                            adoDataRowCamera("camera_group_no") = mCamera_group.no
                        End If
                        adoDataRowCamera("status") = mSetCamera.status
                        If mSetCamera.area_desc.Trim <> "" Then
                            adoDataRowCamera("area_desc") = mSetCamera.area_desc
                        End If
                        adoDataRowCamera("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDaCamera.Update(adoDsCamera.Tables("camera_t"))
                        adoDsCamera.Tables("camera_t").AcceptChanges()
                    End If
                    Dim mCamera As New camera_t
                    bFlag = GetCamera(adoConnection, mSetCamera.ip_address, mCamera)
                    '新增備註資料
                    sSql = "SELECT * FROM desc_camera_t WHERE no = 0"
                    Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsDesc As New DataSet
                    Dim adoDataRowDesc As DataRow
                    Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                    adoDaDesc.Fill(adoDsDesc, "desc_camera_t")
                    adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                    adoDataRowDesc = adoDsDesc.Tables("desc_camera_t").NewRow
                    adoDataRowDesc("description") = mSetCamera.desc_camera
                    adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowDesc("camera_no") = mCamera.no
                    adoDsDesc.Tables("desc_camera_t").Rows.Add(adoDataRowDesc)
                    adoDaDesc.Update(adoDsDesc.Tables("desc_camera_t"))
                    adoDsDesc.Tables("desc_camera_t").AcceptChanges()
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If mSetCamera.operatemode = "C" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料新增完成"
                    Else
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料更新完成"
                    End If
                    Call WriteLogFile(smLogFilePath, "[E_02_SetCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[E_02_SetCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[E_02_SetCamera]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯CAMERA 設定資料 :" & ex.Message
            mReturn.returndescription = "編輯CAMERA 設定資料 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得CAMERA 串流資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function E_03_GetCameraStream(camera_group_name As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetCameraStream As New GetCameraStreamModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[E_03_GetCameraStream]" & "step1." & "[Input] :" & "camera_group_name:" & camera_group_name)

            If String.IsNullOrEmpty(camera_group_name) Then
                mGetCameraStream.returnstatus = 0
                mGetCameraStream.returndescription = "查詢條件錯誤，請輸入查詢條件"
                Call WriteLogFile(smLogFilePath, "[E_03_GetCameraStream]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetCameraStream))
                Return JsonConvert.SerializeObject(mGetCameraStream)
            Else
                If camera_group_name.Trim <> "" Then
                    adoConnection.ConnectionString = DbConString(smDbIP)
                    adoConnection.Open()
                    If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                        Dim mCam As New camera_group_t
                        If GetCamera_group(adoConnection, camera_group_name, mCam) Then
                            sSqlWhere = sSqlWhere & " AND camera_group_no=" & mCam.no
                            sSql = "SELECT * FROM camera_t WHERE 0=0 " & sSqlWhere & " ORDER BY no"
                            Dim adoCamera As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoCameraDataSet As New DataSet
                            Dim nCameraCount As Int32
                            adoCamera.Fill(adoCameraDataSet, "camera_t")
                            nCameraCount = adoCameraDataSet.Tables("camera_t").Rows.Count
                            Dim mCameralist As New List(Of CameraStream_listModel)
                            For ni = 0 To nCameraCount - 1
                                Dim mRtsp As New room_rtsp_t
                                Dim bFlag As Boolean
                                bFlag = GetRtsp(adoConnection, adoCameraDataSet.Tables("camera_t").Rows(ni)("ip_address"), mRtsp)
                                mCameralist.Add(New CameraStream_listModel() With {
                                            .ip_address = adoCameraDataSet.Tables("camera_t").Rows(ni)("ip_address"),
                                            .streamstatus = 1,
                                            .streamurl = mRtsp.camws,
                                            .cameraname = adoCameraDataSet.Tables("camera_t").Rows(ni)("area_desc")
                                            })
                            Next
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mGetCameraStream.returnstatus = 1
                            mGetCameraStream.returndescription = "成功"
                            mGetCameraStream.camera_stream_list = mCameralist
                            Call WriteLogFile(smLogFilePath, "[E_03_GetCameraStream]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetCameraStream))
                            Return JsonConvert.SerializeObject(mGetCameraStream)
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mGetCameraStream.returnstatus = 0
                            mGetCameraStream.returndescription = "查無監視器群組資料"
                            Call WriteLogFile(smLogFilePath, "[E_03_GetCameraStream]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetCameraStream))
                            Return JsonConvert.SerializeObject(mGetCameraStream)
                        End If
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mGetCameraStream.returnstatus = 0
                        mGetCameraStream.returndescription = "資料庫開啟失敗"
                        Call WriteLogFile(smLogFilePath, "[E_03_GetCameraStream]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetCameraStream))
                        Return JsonConvert.SerializeObject(mGetCameraStream)
                    End If
                Else
                    mGetCameraStream.returnstatus = 0
                    mGetCameraStream.returndescription = "查詢條件錯誤，請輸入查詢條件"
                    Call WriteLogFile(smLogFilePath, "[E_03_GetCameraStream]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetCameraStream))
                    Return JsonConvert.SerializeObject(mGetCameraStream)
                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[E_03_GetCameraStream]" & "[Exception] :" & "camera_group_name:" & camera_group_name & ";" & ex.Message)
            mGetCameraStream.returnstatus = 0
            'mGetCameraStream.returndescription = "取得CAMERA 串流資料異常 :" & ex.Message
            mGetCameraStream.returndescription = "取得CAMERA 串流資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetCameraStream)
        End Try
    End Function
    <WebMethod(Description:="取得CAMERA 群組設定資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function E_04_GetCameraGroup(camera_group_name As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetCameraGroup As New GetCameraGroupModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[E_04_GetCameraGroup]" & "step1." & "[Input] :" & "camera_group_name:" & camera_group_name)

            If String.IsNullOrEmpty(camera_group_name) Then
                mGetCameraGroup.returnstatus = 0
                mGetCameraGroup.returndescription = "查詢條件錯誤，請輸入查詢條件"
                Call WriteLogFile(smLogFilePath, "[E_04_GetCameraGroup]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetCameraGroup))
                Return JsonConvert.SerializeObject(mGetCameraGroup)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                If camera_group_name = "ALL" Then
                    sSql = "SELECT * FROM camera_group_t WHERE no<>4 ORDER BY camera_group_name  "
                Else
                    sSql = "SELECT * FROM camera_group_t WHERE  no<>4 AND camera_group_name like '%" & camera_group_name & "%' ORDER BY camera_group_name  "
                End If

                Dim adoCamera As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoCameraDataSet As New DataSet
                Dim nCameraCount As Int32
                adoCamera.Fill(adoCameraDataSet, "camera_group_t")
                nCameraCount = adoCameraDataSet.Tables("camera_group_t").Rows.Count
                Dim mCameralist As New List(Of CameraGroup_listModel)
                For ni = 0 To nCameraCount - 1
                    mCameralist.Add(New CameraGroup_listModel() With {
                                    .camera_group_no = adoCameraDataSet.Tables("camera_group_t").Rows(ni)("no"),
                                    .camera_group_name = adoCameraDataSet.Tables("camera_group_t").Rows(ni)("camera_group_name")
                                    })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetCameraGroup.returnstatus = 1
                mGetCameraGroup.returndescription = "成功"
                mGetCameraGroup.camera_group_list = mCameralist
                Call WriteLogFile(smLogFilePath, "[E_04_GetCameraGroup]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetCameraGroup))
                Return JsonConvert.SerializeObject(mGetCameraGroup)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetCameraGroup.returnstatus = 0
                mGetCameraGroup.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[E_04_GetCameraGroup]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetCameraGroup))
                Return JsonConvert.SerializeObject(mGetCameraGroup)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[E_04_GetCameraGroup]" & "step1." & "[Exception] :" & "camera_group_name:" & camera_group_name & ";" & ex.Message)
            mGetCameraGroup.returnstatus = 0
            'mGetCameraGroup.returndescription = "取得CAMERA 群組設定資料異常 :" & ex.Message
            mGetCameraGroup.returndescription = "取得CAMERA 群組設定資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetCameraGroup)
        End Try

    End Function
    <WebMethod(Description:="編輯CAMERA 群組設定資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function E_05_SetCameraGroup(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[E_05_SetCameraGroup]" & "step1." & "[Input] :" & sJsonString)

            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料"
                Call WriteLogFile(smLogFilePath, "[E_05_SetCameraGroup]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式"
                    Call WriteLogFile(smLogFilePath, "[E_05_SetCameraGroup]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得編輯資料
                Dim mSetCameraGroup As New SetCameraGroupModel
                mSetCameraGroup.operatemode = objJoson("operatemode")
                mSetCameraGroup.bef_camera_group_name = objJoson("bef_camera_group_name")
                mSetCameraGroup.camera_group_name = objJoson("camera_group_name")
                '編輯資料
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim sSql As String = ""
                    Dim mCam As New camera_group_t
                    Dim nGroupno As Int32 = 0
                    If mSetCameraGroup.operatemode = "U" Then
                        If GetCamera_group(adoConnection, mSetCameraGroup.bef_camera_group_name, mCam) Then
                            nGroupno = mCam.no
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "查無監視器群組資料"
                            Call WriteLogFile(smLogFilePath, "[E_05_SetCameraGroup]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    End If
                    sSql = "SELECT * FROM camera_group_t WHERE no=" & nGroupno
                    Dim adoDaCamera As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsCamera As New DataSet
                    Dim adoDataRowCamera As DataRow
                    Dim adoCbCamera As New MySqlConnector.MySqlCommandBuilder(adoDaCamera)
                    adoDaCamera.Fill(adoDsCamera, "camera_group_t")
                    Dim nCameraCnt As Long = adoDsCamera.Tables("camera_group_t").Rows.Count
                    If mSetCameraGroup.operatemode = "C" Then
                        adoDaCamera.InsertCommand = adoCbCamera.GetInsertCommand()
                        adoDataRowCamera = adoDsCamera.Tables("camera_group_t").NewRow
                        adoDataRowCamera("camera_group_name") = mSetCameraGroup.camera_group_name
                        adoDsCamera.Tables("camera_group_t").Rows.Add(adoDataRowCamera)
                        adoDaCamera.Update(adoDsCamera.Tables("camera_group_t"))
                        adoDsCamera.Tables("camera_group_t").AcceptChanges()
                    Else
                        adoDaCamera.UpdateCommand = adoCbCamera.GetUpdateCommand
                        adoDataRowCamera = adoDsCamera.Tables("camera_group_t").Rows(0)
                        adoDataRowCamera("camera_group_name") = mSetCameraGroup.camera_group_name
                        adoDaCamera.Update(adoDsCamera.Tables("camera_group_t"))
                        adoDsCamera.Tables("camera_group_t").AcceptChanges()
                    End If
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If mSetCameraGroup.operatemode = "C" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料新增完成"
                    Else
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料更新完成"
                    End If
                    Call WriteLogFile(smLogFilePath, "[E_05_SetCameraGroup]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[E_05_SetCameraGroup]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[E_05_SetCameraGroup]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯CAMERA 群組設定資料異常 :" & ex.Message
            mReturn.returndescription = "編輯CAMERA 群組設定資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="重啟CAMERA RTSP")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function E_06_ReStartCameraRtsp(ip_address As String) As String
        Dim sSql As String 'SQL 語法
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim wsWebRtspA As New WebRtspA.IoTControl
        Dim wsWebRtspB As New WebRtspB.IoTControl
        Dim wsWebRtspC As New WebRtspC.IoTControl
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[E_06_ReStartCameraRtsp]" & "step1." & "[Input] :" & ip_address)

            '判斷是否有輸入資料
            If String.IsNullOrEmpty(ip_address) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "IP位址錯誤，請輸入IP位址"
                Call WriteLogFile(smLogFilePath, "[E_06_ReStartCameraRtsp]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '已IP判斷需要呼叫 WEB SERVICE
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    sSql = "SELECT * FROM room_rtsp_t WHERE camip='" & ip_address.Trim & "'"
                    Dim adoCamera As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoCameraDataSet As New DataSet
                    Dim nCameraCount As Int32
                    Dim sRtspReturn As String = ""
                    adoCamera.Fill(adoCameraDataSet, "room_rtsp_t")
                    nCameraCount = adoCameraDataSet.Tables("room_rtsp_t").Rows.Count
                    If nCameraCount > 0 Then
                        Dim nCamerano As Int32 = adoCameraDataSet.Tables("room_rtsp_t").Rows(0)("no")
                        If smAreaNmae = "內湖" Then '內湖 1-52   207 '內湖 53-86  206 '內湖 87-129 204
                            If nCamerano >= 1 And nCamerano <= 52 Then '
                                sRtspReturn = wsWebRtspA.OpenRtspByNode(ip_address)
                            ElseIf nCamerano >= 53 And nCamerano <= 86 Then
                                sRtspReturn = wsWebRtspB.OpenRtspByNode(ip_address)
                            Else
                                sRtspReturn = wsWebRtspC.OpenRtspByNode(ip_address)
                            End If
                        ElseIf smAreaNmae = "新竹" Then '新竹 1-52   33  '新竹 53-68 101-104  31  '新竹 69-100 32
                            If nCamerano >= 1 And nCamerano <= 52 Then
                                sRtspReturn = wsWebRtspA.OpenRtspByNode(ip_address)
                            ElseIf (nCamerano >= 53 And nCamerano <= 68) Then
                                sRtspReturn = wsWebRtspB.OpenRtspByNode(ip_address)
                            Else
                                sRtspReturn = wsWebRtspC.OpenRtspByNode(ip_address)
                            End If
                        End If
                    End If
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 1
                    'mReturn.returndescription = "成功" & sRtspReturn
                    mReturn.returndescription = "鏡頭已重新啟動,請稍後..."
                    Call WriteLogFile(smLogFilePath, "[E_06_ReStartCameraRtsp]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[E_06_ReStartCameraRtsp]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If


            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[E_06_ReStartCameraRtsp]" & "[Exception] :" & ip_address & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "重啟CAMERA RTSP異常 :" & ex.Message
            mReturn.returndescription = "重啟CAMERA RTSP異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得話務LOG資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function F_01_GetPbxRecord(ext_num As String, start_datetime As String, end_datetime As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetPbxRecord As New GetPbxRecordModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[F_01_GetPbxRecord]" & "step1." & "[Input] :" & "ext_num:" & ext_num & ";" & "start_datetime:" & start_datetime & ";" & "end_datetime:" & end_datetime)
            If start_datetime.Trim <> "" Then
                sSqlWhere = sSqlWhere & " AND created_t>='" & start_datetime & "'"
            End If
            If end_datetime.Trim <> "" Then
                sSqlWhere = sSqlWhere & " AND created_t<='" & end_datetime & "'"
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                If String.IsNullOrEmpty(ext_num) = False Then
                    If ext_num.Trim <> "ALL" Then
                        'pbx_map_t 取得 like no 資料
                        sSql = "SELECT no FROM pbx_map_t WHERE ext_num like '%" & ext_num.Trim & "%'"
                        Dim adoEmp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoEmpDataSet As New DataSet
                        Dim nEmpCount As Int32
                        adoEmp.Fill(adoEmpDataSet, "pbx_map_t")
                        nEmpCount = adoEmpDataSet.Tables("pbx_map_t").Rows.Count
                        If nEmpCount = 0 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mGetPbxRecord.returnstatus = 0
                            mGetPbxRecord.returndescription = "查無資料"
                            Call WriteLogFile(smLogFilePath, "[F_01_GetPbxRecord]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxRecord))
                            Return JsonConvert.SerializeObject(mGetPbxRecord)
                        Else
                            Dim sTemp As String = ""
                            For ni = 0 To nEmpCount - 1
                                If ni = nEmpCount - 1 Then
                                    sTemp = sTemp & adoEmpDataSet.Tables("pbx_map_t").Rows(ni)("no")
                                Else
                                    sTemp = sTemp & adoEmpDataSet.Tables("pbx_map_t").Rows(ni)("no") & ","
                                End If
                            Next
                            sSqlWhere = sSqlWhere & " AND pbx_map_no in (" & sTemp & ")"
                        End If
                    End If
                End If
                sSql = "SELECT * FROM pbx_record_file_t WHERE 0=0 " & sSqlWhere & " ORDER BY created_t LIMIT 500"
                Dim adoPbx As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoPbxDataSet As New DataSet
                Dim nPbxCount As Int32
                adoPbx.Fill(adoPbxDataSet, "pbx_record_file_t")
                nPbxCount = adoPbxDataSet.Tables("pbx_record_file_t").Rows.Count
                Dim mPbxlist As New List(Of Pbxrecord_listModel)
                For ni = 0 To nPbxCount - 1
                    Dim mNewPbx As New pbx_map_t
                    Dim bFlag As Boolean
                    bFlag = GetPbxMap(adoConnection, adoPbxDataSet.Tables("pbx_record_file_t").Rows(ni)("pbx_map_no"), mNewPbx)
                    Dim dStart As DateTime = adoPbxDataSet.Tables("pbx_record_file_t").Rows(ni)("dial_start_t")
                    Dim dEnd As DateTime = adoPbxDataSet.Tables("pbx_record_file_t").Rows(ni)("dial_end_t")
                    mPbxlist.Add(New Pbxrecord_listModel() With {
                                    .ext_num = mNewPbx.ext_num,
                                    .dialstatus = adoPbxDataSet.Tables("pbx_record_file_t").Rows(ni)("dialstatus"),
                                    .linesataus = adoPbxDataSet.Tables("pbx_record_file_t").Rows(ni)("linesataus"),
                                    .phone = adoPbxDataSet.Tables("pbx_record_file_t").Rows(ni)("phone"),
                                    .dial_start_t = dStart.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .dial_end_t = dEnd.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .record_file = adoPbxDataSet.Tables("pbx_record_file_t").Rows(ni)("record_file")
                                    })
                Next
                If nPbxCount = 0 Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mGetPbxRecord.returnstatus = 0
                    mGetPbxRecord.returndescription = "查無資料"
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mGetPbxRecord.returnstatus = 1
                    mGetPbxRecord.returndescription = "成功"
                    mGetPbxRecord.pbxrecord_list = mPbxlist
                End If
                Call WriteLogFile(smLogFilePath, "[F_01_GetPbxRecord]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxRecord))
                Return JsonConvert.SerializeObject(mGetPbxRecord)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetPbxRecord.returnstatus = 0
                mGetPbxRecord.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[F_01_GetPbxRecord]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxRecord))
                Return JsonConvert.SerializeObject(mGetPbxRecord)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[F_01_GetPbxRecord]" & "[Exception] :" & "ext_num:" & ext_num & ";" & "start_datetime:" & start_datetime & ";" & "end_datetime:" & end_datetime & ";" & ex.Message)
            mGetPbxRecord.returnstatus = 0
            'mGetPbxRecord.returndescription = "取得話務LOG資料異常 :" & ex.Message
            mGetPbxRecord.returndescription = "取得話務LOG資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetPbxRecord)
        End Try
    End Function
    <WebMethod(Description:="下載錄音檔")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function F_01A_GetPbxRecordFile(ext_num As String, record_file As String) As String
        '變數宣告
        Dim sSql As String = "" 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetPbxRecord As New GetReturnSatusModel
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[F_01A_GetPbxRecordFile]" & "step1." & "[Input] :" & "ext_num:" & ext_num & ";" & "record_file:" & record_file)

            If String.IsNullOrEmpty(ext_num) And String.IsNullOrEmpty(record_file) Then
                mGetPbxRecord.returnstatus = 0
                mGetPbxRecord.returndescription = "查詢條件錯誤，請輸入查詢條件"
                Call WriteLogFile(smLogFilePath, "[F_01A_GetPbxRecordFile]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxRecord))
                Return JsonConvert.SerializeObject(mGetPbxRecord)
            Else
                If String.IsNullOrEmpty(ext_num) Then
                    mGetPbxRecord.returnstatus = 0
                    mGetPbxRecord.returndescription = "分機號碼錯誤，請輸入分機號碼"
                    Call WriteLogFile(smLogFilePath, "[F_01A_GetPbxRecordFile]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxRecord))
                    Return JsonConvert.SerializeObject(mGetPbxRecord)
                End If
                If String.IsNullOrEmpty(record_file) Then
                    mGetPbxRecord.returnstatus = 0
                    mGetPbxRecord.returndescription = "錄音檔檔名錯誤，請輸入錄音檔檔名"
                    Call WriteLogFile(smLogFilePath, "[F_01A_GetPbxRecordFile]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxRecord))
                    Return JsonConvert.SerializeObject(mGetPbxRecord)
                End If
                Dim sTemp As String
                Select Case smAreaNmae
                    Case "內湖"
                        sTemp = F03_Pux_Request("10.20.32.21", "10.20.32.23", record_file)
                    Case "新竹"
                        sTemp = F03_Pux_Request("10.20.76.211", "10.20.76.212", record_file)
                    Case Else
                        sTemp = F03_Pux_Request("10.20.32.21", "10.20.32.23", record_file)
                End Select

                If sTemp <> "" Then
                    mGetPbxRecord.returnstatus = 1
                    mGetPbxRecord.returndescription = sTemp
                    Call WriteLogFile(smLogFilePath, "[F_01A_GetPbxRecordFile]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxRecord))
                    Return JsonConvert.SerializeObject(mGetPbxRecord)
                Else
                    mGetPbxRecord.returnstatus = 0
                    mGetPbxRecord.returndescription = "錄音檔下載失敗"
                    Call WriteLogFile(smLogFilePath, "[F_01A_GetPbxRecordFile]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxRecord))
                    Return JsonConvert.SerializeObject(mGetPbxRecord)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[F_01A_GetPbxRecordFile]" & "[Exception] :" & "ext_num:" & ext_num & ";" & "record_file:" & record_file & ";" & ex.Message)
            mGetPbxRecord.returnstatus = 0
            'mGetPbxRecord.returndescription = "下載錄音檔異常 :" & ex.Message
            mGetPbxRecord.returndescription = "下載錄音檔異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetPbxRecord)
        End Try
    End Function
    <WebMethod(Description:="取得緊急求救LOG資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function F_02_GetPbxUrgent(ext_num As String, event_status As Int32, start_datetime As String, end_datetime As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetPbxUrgent As New GetPbxUrgentModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[F_02_GetPbxUrgent]" & "step1." & "[Input] :" & "ext_num:" & ext_num & ";" & "event_status:" & event_status & "start_datetime:" & start_datetime & ";" & "end_datetime:" & end_datetime)

            If String.IsNullOrEmpty(ext_num) And String.IsNullOrEmpty(start_datetime) And String.IsNullOrEmpty(end_datetime) Then
                mGetPbxUrgent.returnstatus = 0
                mGetPbxUrgent.returndescription = "查詢條件錯誤，請輸入查詢條件"
                Call WriteLogFile(smLogFilePath, "[F_02_GetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxUrgent))
                Return JsonConvert.SerializeObject(mGetPbxUrgent)
            Else
                If ext_num.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " And ext_num Like '%" & ext_num & "%'"
                End If
                If start_datetime.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND created_t>='" & start_datetime & "'"
                End If
                If end_datetime.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND created_t<='" & end_datetime & "'"
                End If
                If end_datetime.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND created_t<='" & end_datetime & "'"
                End If
                If event_status = 0 Then
                    sSqlWhere = sSqlWhere & " AND event_status=0"
                End If
                If event_status = 1 Then
                    sSqlWhere = sSqlWhere & " AND event_status=1"
                End If
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    sSql = "SELECT * FROM pbx_urgent_t WHERE 0=0 " & sSqlWhere
                    Dim adoPbx As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoPbxDataSet As New DataSet
                    Dim nPbxCount As Int32
                    adoPbx.Fill(adoPbxDataSet, "pbx_urgent_t")
                    nPbxCount = adoPbxDataSet.Tables("pbx_urgent_t").Rows.Count
                    Dim mPbxlist As New List(Of Pbxurgent_listModel)
                    For ni = 0 To nPbxCount - 1
                        '查詢備註資料
                        sSql = "SELECT * FROM desc_pbx_urgent_t WHERE pbx_urgent_no=" & adoPbxDataSet.Tables("pbx_urgent_t").Rows(ni)("no")
                        Dim adoDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDescDataSet As New DataSet
                        Dim nDescCount As Int32
                        adoDesc.Fill(adoDescDataSet, "desc_pbx_urgent_t")
                        nDescCount = adoDescDataSet.Tables("desc_pbx_urgent_t").Rows.Count
                        Dim mDesclist As New List(Of Desc_urgentModel)
                        For nj = 0 To nDescCount - 1
                            Dim dTemp As DateTime = adoDescDataSet.Tables("desc_pbx_urgent_t").Rows(nj)("created_t")
                            mDesclist.Add(New Desc_urgentModel() With {
                                    .created_t = dTemp.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .pbx_urgent_no = adoDescDataSet.Tables("desc_pbx_urgent_t").Rows(nj)("pbx_urgent_no"),
                                    .description = adoDescDataSet.Tables("desc_pbx_urgent_t").Rows(nj)("description")
                                    })
                        Next
                        '回傳紀錄
                        Dim dStart As DateTime = adoPbxDataSet.Tables("pbx_urgent_t").Rows(ni)("created_t")
                        Dim dEnd As DateTime = adoPbxDataSet.Tables("pbx_urgent_t").Rows(ni)("closed_t")
                        Dim mNewPbx As New pbx_map_t
                        Dim bFlag As Boolean
                        bFlag = GetPbxMap(adoConnection, adoPbxDataSet.Tables("pbx_urgent_t").Rows(ni)("ext_num"), "", mNewPbx)
                        mPbxlist.Add(New Pbxurgent_listModel() With {
                                    .ext_num = adoPbxDataSet.Tables("pbx_urgent_t").Rows(ni)("ext_num"),
                                    .explanation = mNewPbx.explanation,
                                    .created_t = dStart.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .closed_t = dEnd.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .desc_urgent = mDesclist
                                    })
                    Next
                    If nPbxCount = 0 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mGetPbxUrgent.returnstatus = 0
                        mGetPbxUrgent.returndescription = "查無資料"
                        Call WriteLogFile(smLogFilePath, "[F_02_GetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxUrgent))
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mGetPbxUrgent.returnstatus = 1
                        mGetPbxUrgent.returndescription = "成功"
                        Call WriteLogFile(smLogFilePath, "[F_02_GetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxUrgent))
                        mGetPbxUrgent.pbxurgent_list = mPbxlist
                    End If
                    Return JsonConvert.SerializeObject(mGetPbxUrgent)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mGetPbxUrgent.returnstatus = 0
                    mGetPbxUrgent.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[F_02_GetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxUrgent))
                    Return JsonConvert.SerializeObject(mGetPbxUrgent)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[F_02_GetPbxUrgent]" & "[Exception] :" & "ext_num:" & ext_num & ";" & "event_status:" & event_status & "start_datetime:" & start_datetime & ";" & "end_datetime:" & end_datetime & ";" & ex.Message)
            mGetPbxUrgent.returnstatus = 0
            'mGetPbxUrgent.returndescription = "取得緊急求救LOG資料異常 :" & ex.Message
            mGetPbxUrgent.returndescription = "取得緊急求救LOG資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetPbxUrgent)
        End Try
    End Function
    <WebMethod(Description:="編輯緊急求救備註資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function F_03_SetPbxUrgent(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[F_03_SetPbxUrgent]" & "step1." & "[Input] :" & sJsonString)

            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料"
                Call WriteLogFile(smLogFilePath, "[F_03_SetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式"
                    Call WriteLogFile(smLogFilePath, "[F_03_SetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得編輯資料
                Dim mSetPbxUrgent As New SetPbxUrgentModel
                mSetPbxUrgent.operatemode = objJoson("operatemode")
                mSetPbxUrgent.pbx_urgent_no = objJoson("pbx_urgent_no")
                mSetPbxUrgent.employee_sn = objJoson("employee_sn")
                mSetPbxUrgent.description = objJoson("description")
                If String.IsNullOrEmpty(mSetPbxUrgent.pbx_urgent_no) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "緊急求救記錄編號錯誤，請輸入緊急求救記錄編號"
                    Call WriteLogFile(smLogFilePath, "[F_03_SetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If String.IsNullOrEmpty(mSetPbxUrgent.employee_sn) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "操作員工工號無效，請輸入有效的操作員工工號"
                    Call WriteLogFile(smLogFilePath, "[F_03_SetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If String.IsNullOrEmpty(mSetPbxUrgent.description) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "緊急求救備註錯誤，請輸入緊急求救備註"
                    Call WriteLogFile(smLogFilePath, "[F_03_SetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim mEmp As New employee_t
                    If GetEmployeeData(adoConnection, mSetPbxUrgent.employee_sn, "", mEmp) = False Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無操作員工工號"
                        Call WriteLogFile(smLogFilePath, "[F_03_SetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    Dim sSql As String = ""
                    If mSetPbxUrgent.operatemode = "U" Then
                        sSql = "SELECT * FROM desc_pbx_urgent_t WHERE pbx_urgent_no=" & mSetPbxUrgent.pbx_urgent_no
                    Else
                        sSql = "SELECT * FROM desc_pbx_urgent_t WHERE pbx_urgent_no=0"
                    End If
                    Dim adoDaPbxUrgent As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsPbxUrgent As New DataSet
                    Dim adoDataRowPbxUrgent As DataRow
                    Dim adoCbPbxUrgent As New MySqlConnector.MySqlCommandBuilder(adoDaPbxUrgent)
                    adoDaPbxUrgent.Fill(adoDsPbxUrgent, "desc_pbx_urgent_t")
                    Dim nPbxUrgentCnt As Long = adoDsPbxUrgent.Tables("desc_pbx_urgent_t").Rows.Count
                    If mSetPbxUrgent.operatemode = "U" And nPbxUrgentCnt = 0 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無資料"
                        Call WriteLogFile(smLogFilePath, "[F_03_SetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If mSetPbxUrgent.operatemode = "C" Then
                        adoDaPbxUrgent.InsertCommand = adoCbPbxUrgent.GetInsertCommand()
                        adoDataRowPbxUrgent = adoDsPbxUrgent.Tables("desc_pbx_urgent_t").NewRow
                        adoDataRowPbxUrgent("description") = mSetPbxUrgent.description
                        adoDataRowPbxUrgent("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowPbxUrgent("pbx_urgent_no") = mSetPbxUrgent.pbx_urgent_no
                        adoDataRowPbxUrgent("employee_num") = mEmp.no
                        adoDsPbxUrgent.Tables("desc_pbx_urgent_t").Rows.Add(adoDataRowPbxUrgent)
                        adoDaPbxUrgent.Update(adoDsPbxUrgent.Tables("desc_pbx_urgent_t"))
                        adoDsPbxUrgent.Tables("desc_pbx_urgent_t").AcceptChanges()
                    ElseIf mSetPbxUrgent.operatemode = "U" Then
                        adoDaPbxUrgent.UpdateCommand = adoCbPbxUrgent.GetUpdateCommand
                        adoDataRowPbxUrgent = adoDsPbxUrgent.Tables("desc_pbx_urgent_t").Rows(0)
                        adoDataRowPbxUrgent("description") = mSetPbxUrgent.description
                        adoDataRowPbxUrgent("employee_num") = mEmp.no
                        adoDaPbxUrgent.Update(adoDsPbxUrgent.Tables("desc_pbx_urgent_t"))
                        adoDsPbxUrgent.Tables("desc_pbx_urgent_t").AcceptChanges()
                    End If
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If mSetPbxUrgent.operatemode = "C" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料新增完成"
                    Else
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料更新完成"
                    End If
                    Call WriteLogFile(smLogFilePath, "[F_03_SetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[F_03_SetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[F_03_SetPbxUrgent]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯緊急求救備註資料異常 :" & ex.Message
            mReturn.returndescription = "編輯緊急求救備註資料異常 : 請聯絡維護工程師" & ex.Message
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得分機分配對應表資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function F_04_GetPbxMap(floor As Int16, ext_num As String, recording_type As Int32, explanation As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetPbxMap As New GetPbxMapModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[F_04_GetPbxMap]" & "step1." & "[Input] :" & "floor:" & floor & ";" & "ext_num:" & ext_num & ";" & "recording_type:" & recording_type & ";" & "explanation:" & explanation)

            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                If floor <> 0 Then
                    Dim mDef As New default_setting_t
                    If GetDefaultSettingByFloor(adoConnection, floor, mDef) Then
                        sSqlWhere = sSqlWhere & " AND default_setting_no=" & mDef.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mGetPbxMap.returnstatus = 0
                        mGetPbxMap.returndescription = "查無樓層資料"
                        Call WriteLogFile(smLogFilePath, "[F_04_GetPbxMap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxMap))
                        Return JsonConvert.SerializeObject(mGetPbxMap)
                    End If
                End If
                If ext_num.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND ext_num like '%" & ext_num & "%'"
                End If
                If explanation.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND explanation like '%" & explanation & "%'"
                End If
                If recording_type >= 0 And recording_type <= 1 Then
                    sSqlWhere = sSqlWhere & " AND recording_type=" & recording_type
                End If
                sSql = "SELECT * FROM pbx_map_t WHERE 0=0 " & sSqlWhere
                Dim adoPbxMap As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoPbxMapDataSet As New DataSet
                Dim nPbxMapCount As Int32
                adoPbxMap.Fill(adoPbxMapDataSet, "pbx_map_t")
                nPbxMapCount = adoPbxMapDataSet.Tables("pbx_map_t").Rows.Count
                Dim mPbxMaplist As New List(Of Pbxmap_listModel)
                For ni = 0 To nPbxMapCount - 1
                    Dim mNewDef As New default_setting_t
                    Dim mRoom As New room_list_t
                    Dim bFlag As Boolean
                    bFlag = GetDefaultSetting(adoConnection, adoPbxMapDataSet.Tables("pbx_map_t").Rows(ni)("default_setting_no"), mNewDef)
                    bFlag = GetRoom(adoConnection, adoPbxMapDataSet.Tables("pbx_map_t").Rows(ni)("room_list_no"), mRoom)
                    mPbxMaplist.Add(New Pbxmap_listModel() With {
                                    .floor = mNewDef.floor,
                                    .ext_num = adoPbxMapDataSet.Tables("pbx_map_t").Rows(ni)("ext_num"),
                                    .recording_type = adoPbxMapDataSet.Tables("pbx_map_t").Rows(ni)("recording_type"),
                                    .explanation = adoPbxMapDataSet.Tables("pbx_map_t").Rows(ni)("explanation"),
                                    .room_no = mRoom.room_no
                                    })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetPbxMap.returnstatus = 1
                mGetPbxMap.returndescription = "成功"
                mGetPbxMap.pbxmap_list = mPbxMaplist
                Call WriteLogFile(smLogFilePath, "[F_04_GetPbxMap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxMap))
                Return JsonConvert.SerializeObject(mGetPbxMap)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetPbxMap.returnstatus = 0
                mGetPbxMap.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[F_04_GetPbxMap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetPbxMap))
                Return JsonConvert.SerializeObject(mGetPbxMap)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[F_04_GetPbxMap]" & "[Exception] :" & "floor:" & floor & ";" & "ext_num:" & ext_num & ";" & "recording_type:" & recording_type & ";" & "explanation:" & explanation & ";" & ex.Message)
            mGetPbxMap.returnstatus = 0
            'mGetPbxMap.returndescription = "取得分機分配對應表資料異常 :" & ex.Message
            mGetPbxMap.returndescription = "取得分機分配對應表資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetPbxMap)
        End Try
    End Function
    <WebMethod(Description:="編輯分機分配對應表資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function F_05_SetPbxMap(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[F_05_SetPbxMap]" & "step1." & "[Input] :" & sJsonString)

            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料"
                Call WriteLogFile(smLogFilePath, "[F_05_SetPbxMap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式"
                    Call WriteLogFile(smLogFilePath, "[F_05_SetPbxMap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得編輯資料
                Dim mSetPbxMap As New SetPbxMapModel
                mSetPbxMap.operatemode = objJoson("operatemode")
                mSetPbxMap.floor = objJoson("floor")
                mSetPbxMap.ext_num = objJoson("ext_num")
                mSetPbxMap.recording_type = objJoson("recording_type")
                mSetPbxMap.explanation = objJoson("explanation")
                mSetPbxMap.room_no = objJoson("room_no")
                If String.IsNullOrEmpty(mSetPbxMap.ext_num) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "分機號碼錯誤，請輸入分機號碼"
                    Call WriteLogFile(smLogFilePath, "[F_05_SetPbxMap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim mNewDef As New default_setting_t
                    If GetDefaultSettingByFloor(adoConnection, mSetPbxMap.floor, mNewDef) = False Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無樓層資料"
                        Call WriteLogFile(smLogFilePath, "[F_05_SetPbxMap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    Dim sSql As String = ""
                    If mSetPbxMap.operatemode = "U" Then
                        sSql = "SELECT * FROM pbx_map_t WHERE ext_num='" & mSetPbxMap.ext_num & "'"
                    Else
                        sSql = "SELECT * FROM pbx_map_t WHERE no=0"
                    End If
                    Dim adoDaPbxMap As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsPbxMap As New DataSet
                    Dim adoDataRowPbxMap As DataRow
                    Dim adoCbPbxMap As New MySqlConnector.MySqlCommandBuilder(adoDaPbxMap)
                    adoDaPbxMap.Fill(adoDsPbxMap, "pbx_map_t")
                    Dim nPbxMapCnt As Long = adoDsPbxMap.Tables("pbx_map_t").Rows.Count
                    If mSetPbxMap.operatemode = "U" And nPbxMapCnt = 0 Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "分機號碼錯誤，請輸入分機號碼"
                        Call WriteLogFile(smLogFilePath, "[F_05_SetPbxMap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If mSetPbxMap.operatemode = "C" Then
                        adoDaPbxMap.InsertCommand = adoCbPbxMap.GetInsertCommand()
                        adoDataRowPbxMap = adoDsPbxMap.Tables("pbx_map_t").NewRow
                        adoDataRowPbxMap("ext_num") = mSetPbxMap.ext_num
                        adoDataRowPbxMap("ip_address") = "10.20.32.21"
                        adoDataRowPbxMap("recording_type") = mSetPbxMap.recording_type
                        adoDataRowPbxMap("explanation") = mSetPbxMap.explanation
                        adoDataRowPbxMap("default_setting_no") = mNewDef.no
                        adoDataRowPbxMap("room_list_no") = 0
                        adoDsPbxMap.Tables("pbx_map_t").Rows.Add(adoDataRowPbxMap)
                        adoDaPbxMap.Update(adoDsPbxMap.Tables("pbx_map_t"))
                        adoDsPbxMap.Tables("pbx_map_t").AcceptChanges()
                    ElseIf mSetPbxMap.operatemode = "U" Then
                        adoDaPbxMap.UpdateCommand = adoCbPbxMap.GetUpdateCommand
                        adoDataRowPbxMap = adoDsPbxMap.Tables("pbx_map_t").Rows(0)
                        adoDataRowPbxMap("ip_address") = "10.20.32.21"
                        adoDataRowPbxMap("recording_type") = mSetPbxMap.recording_type
                        adoDataRowPbxMap("explanation") = mSetPbxMap.explanation
                        adoDataRowPbxMap("default_setting_no") = mNewDef.no
                        adoDataRowPbxMap("room_list_no") = 0
                        adoDaPbxMap.Update(adoDsPbxMap.Tables("pbx_map_t"))
                        adoDsPbxMap.Tables("pbx_map_t").AcceptChanges()
                    End If
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If mSetPbxMap.operatemode = "C" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料新增完成"
                    Else
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料更新完成"
                    End If
                    Call WriteLogFile(smLogFilePath, "[F_05_SetPbxMap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[F_05_SetPbxMap]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[F_05_SetPbxMap]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯分機分配對應表資料異常 :" & ex.Message
            mReturn.returndescription = "編輯分機分配對應表資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得環控設備設定資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function G_01_GetIoT(floor As Int32, name As String, ip_address As String, status As Int32) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetIoT As New GetIoTModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[G_01_GetIoT]" & "step1." & "[Input] :" & "floor:" & floor & ";" & "name:" & name & ";" & "ip_address:" & ip_address & ";" & "status:" & status)

            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                If floor <> 0 Then
                    Dim mDef As New default_setting_t
                    If GetDefaultSettingByFloor(adoConnection, floor, mDef) Then
                        sSqlWhere = sSqlWhere & " AND default_setting_no=" & mDef.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mGetIoT.returnstatus = 0
                        mGetIoT.returndescription = "查無樓層資料"
                        Call WriteLogFile(smLogFilePath, "[G_01_GetIoT]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetIoT))
                        Return JsonConvert.SerializeObject(mGetIoT)
                    End If
                End If
                If name.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND name like '%" & name & "%'"
                End If
                If ip_address.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND ip_address like '%" & ip_address & "%'"
                End If
                If status >= 0 And status <= 1 Then
                    sSqlWhere = sSqlWhere & " AND status=" & status
                End If
                sSql = "SELECT * FROM iot_t WHERE 0=0 " & sSqlWhere
                Dim adoIot As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoIotDataSet As New DataSet
                Dim nIotCount As Int32
                adoIot.Fill(adoIotDataSet, "iot_t")
                nIotCount = adoIotDataSet.Tables("iot_t").Rows.Count
                Dim mIotlist As New List(Of Iot_listModel)
                For ni = 0 To nIotCount - 1
                    Dim mNewDef As New default_setting_t
                    Dim bFlag As Boolean
                    bFlag = GetDefaultSetting(adoConnection, adoIotDataSet.Tables("iot_t").Rows(ni)("default_setting_no"), mNewDef)
                    mIotlist.Add(New Iot_listModel() With {
                                    .floor = mNewDef.floor,
                                    .name = adoIotDataSet.Tables("iot_t").Rows(ni)("name"),
                                    .ip_address = adoIotDataSet.Tables("iot_t").Rows(ni)("ip_address"),
                                    .status = adoIotDataSet.Tables("iot_t").Rows(ni)("status"),
                                    .hcho_alert = adoIotDataSet.Tables("iot_t").Rows(ni)("hcho_alert"),
                                    .co2_alert = adoIotDataSet.Tables("iot_t").Rows(ni)("co2_alert"),
                                    .pm10_alert = adoIotDataSet.Tables("iot_t").Rows(ni)("pm10_alert"),
                                    .temperature_alert = adoIotDataSet.Tables("iot_t").Rows(ni)("temperature_alert"),
                                    .humidity_alert = adoIotDataSet.Tables("iot_t").Rows(ni)("humidity_alert"),
                                    .hcho_replace = adoIotDataSet.Tables("iot_t").Rows(ni)("hcho_replace"),
                                    .co2_replace = adoIotDataSet.Tables("iot_t").Rows(ni)("co2_replace"),
                                    .pm10_replace = adoIotDataSet.Tables("iot_t").Rows(ni)("pm10_replace"),
                                    .temperature_replace = adoIotDataSet.Tables("iot_t").Rows(ni)("temperature_replace"),
                                    .humidity_replace = adoIotDataSet.Tables("iot_t").Rows(ni)("humidity_replace")
                                    })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetIoT.returnstatus = 1
                mGetIoT.returndescription = "成功"
                mGetIoT.iot_list = mIotlist
                Call WriteLogFile(smLogFilePath, "[G_01_GetIoT]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetIoT))
                Return JsonConvert.SerializeObject(mGetIoT)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetIoT.returnstatus = 0
                mGetIoT.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[G_01_GetIoT]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetIoT))
                Return JsonConvert.SerializeObject(mGetIoT)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[G_01_GetIoT]" & "[Exception] :" & "floor:" & floor & ";" & "name:" & name & ";" & "ip_address:" & ip_address & ";" & "status:" & status & ";" & ex.Message)
            mGetIoT.returnstatus = 0
            'mGetIoT.returndescription = "取得環控設備設定資料異常 :" & ex.Message
            mGetIoT.returndescription = "取得環控設備設定資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetIoT)
        End Try
    End Function
    <WebMethod(Description:="編輯環控設備設定資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function G_02_SetIoT(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[G_02_SetIoT]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式"
                Call WriteLogFile(smLogFilePath, "[G_02_SetIoT]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式"
                    Call WriteLogFile(smLogFilePath, "[G_02_SetIoT]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                '取得編輯資料
                Dim mSetIoT As New SetIoTModel
                mSetIoT.operatemode = objJoson("operatemode")
                mSetIoT.floor = objJoson("floor")
                mSetIoT.name = objJoson("name")
                mSetIoT.ip_address = objJoson("ip_address")
                mSetIoT.status = objJoson("status")
                mSetIoT.hcho_alert = objJoson("hcho_alert")
                mSetIoT.co2_alert = objJoson("co2_alert")
                mSetIoT.pm10_alert = objJoson("pm10_alert")
                mSetIoT.temperature_alert = objJoson("temperature_alert")
                mSetIoT.humidity_alert = objJoson("humidity_alert")
                mSetIoT.hcho_replace = objJoson("hcho_replace")
                mSetIoT.co2_replace = objJoson("co2_replace")
                mSetIoT.pm10_replace = objJoson("pm10_replace")
                mSetIoT.temperature_replace = objJoson("temperature_replace")
                mSetIoT.humidity_replace = objJoson("humidity_replace")
                mSetIoT.employee_sn = objJoson("employee_sn")
                If mSetIoT.ip_address.Trim = "" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "IP位址錯誤，請輸入IP位址"
                    Call WriteLogFile(smLogFilePath, "[G_02_SetIoT]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                '編輯資料
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim sSql As String = ""
                    Dim mNewDef As New default_setting_t
                    Dim bFlag As Boolean
                    bFlag = GetDefaultSettingByFloor(adoConnection, mSetIoT.floor, mNewDef)
                    Dim mEmp As New employee_t
                    bFlag = GetEmployeeData(adoConnection, mSetIoT.employee_sn, "", mEmp)
                    'If mSetIoT.operatemode = "U" Then
                    '    sSql = "SELECT * FROM iot_t WHERE ip_address='" & mSetIoT.ip_address & "'"
                    'Else
                    '    sSql = "SELECT * FROM iot_t WHERE no=0"
                    'End If
                    sSql = "SELECT * FROM iot_t WHERE ip_address='" & mSetIoT.ip_address & "'"

                    Dim adoDaIot As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsIot As New DataSet
                    Dim adoDataRowIot As DataRow
                    Dim adoCbIot As New MySqlConnector.MySqlCommandBuilder(adoDaIot)
                    adoDaIot.Fill(adoDsIot, "iot_t")
                    Dim nIotCnt As Long = adoDsIot.Tables("iot_t").Rows.Count
                    If mSetIoT.operatemode = "U" Then
                        If nIotCnt = 0 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "查無資料"
                            Call WriteLogFile(smLogFilePath, "[G_02_SetIoT]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        ElseIf nIotCnt > 1 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "編輯失敗：IP位址重複"
                            Call WriteLogFile(smLogFilePath, "[G_02_SetIoT]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    ElseIf mSetIoT.operatemode = "C" And nIotCnt > 0 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "編輯失敗：IP位址重複"
                        Call WriteLogFile(smLogFilePath, "[G_02_SetIoT]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If

                    If mSetIoT.operatemode = "C" Then
                        adoDaIot.InsertCommand = adoCbIot.GetInsertCommand()
                        adoDataRowIot = adoDsIot.Tables("iot_t").NewRow
                        adoDataRowIot("default_setting_no") = mNewDef.no
                        adoDataRowIot("name") = mSetIoT.name
                        adoDataRowIot("ip_address") = mSetIoT.ip_address
                        adoDataRowIot("hcho_alert") = mSetIoT.hcho_alert
                        adoDataRowIot("co2_alert") = mSetIoT.co2_alert
                        adoDataRowIot("pm10_alert") = mSetIoT.pm10_alert
                        adoDataRowIot("temperature_alert") = mSetIoT.temperature_alert
                        adoDataRowIot("humidity_alert") = mSetIoT.humidity_alert
                        adoDataRowIot("hcho_replace") = mSetIoT.hcho_replace
                        adoDataRowIot("co2_replace") = mSetIoT.co2_replace
                        adoDataRowIot("pm10_replace") = mSetIoT.pm10_replace
                        adoDataRowIot("temperature_replace") = mSetIoT.temperature_replace
                        adoDataRowIot("humidity_replace") = mSetIoT.humidity_replace
                        adoDataRowIot("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowIot("status") = mSetIoT.status
                        adoDataRowIot("employee_num") = mEmp.no
                        adoDsIot.Tables("iot_t").Rows.Add(adoDataRowIot)
                        adoDaIot.Update(adoDsIot.Tables("iot_t"))
                        adoDsIot.Tables("iot_t").AcceptChanges()
                    ElseIf mSetIoT.operatemode = "U" Then
                        Dim sUpdateSql As String = ""
                        Dim adoTraUpateCommand As New MySqlConnector.MySqlCommand
                        adoTraUpateCommand.Connection = adoConnection
                        adoTraUpateCommand.CommandTimeout = 0
                        sUpdateSql = "UPDATE iot_t SET default_setting_no=" & mNewDef.no & ",name='" & mSetIoT.name & "',ip_address='" & mSetIoT.ip_address & "',hcho_alert=" & mSetIoT.hcho_alert & ",co2_alert=" & mSetIoT.co2_alert & ",pm10_alert=" & mSetIoT.pm10_alert & ",temperature_alert=" & mSetIoT.temperature_alert & ",humidity_alert=" & mSetIoT.humidity_alert & ",hcho_replace=" & mSetIoT.hcho_replace & ",co2_replace=" & mSetIoT.co2_replace & ",pm10_replace=" & mSetIoT.pm10_replace & ",temperature_replace=" & mSetIoT.temperature_replace & ",humidity_replace=" & mSetIoT.humidity_replace & ",modify_t='" & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") & "',status=" & mSetIoT.status & ",employee_num='" & mEmp.no & "'  WHERE ip_address='" & mSetIoT.ip_address & "'"
                        adoTraUpateCommand.CommandText = sUpdateSql
                        adoTraUpateCommand.ExecuteNonQuery()
                    End If
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If mSetIoT.operatemode = "C" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料新增完成"
                    Else
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料更新完成"
                    End If
                    Call WriteLogFile(smLogFilePath, "[G_02_SetIoT]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[G_02_SetIoT]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[G_02_SetIoT]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯環控設備設定資料異常 :" & ex.Message
            mReturn.returndescription = "編輯環控設備設定資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try

    End Function
    <WebMethod(Description:="取得環控監測資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function G_03_GetIoTList(floor As Int32, status As Int32, name As String, ip_address As String, iot_type As Int32, satrtdatetime As String, enddatetime As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetIoTList As New GetIoTListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[G_03_GetIoTList]" & "step1." & "[Input] :" & "floor:" & floor & ";" & "status:" & status & ";" & "name:" & name & ";" & "ip_address:" & ip_address & "iot_type:" & iot_type & ";" & "satrtdatetime:" & satrtdatetime & ";" & "enddatetime:" & enddatetime)
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                If floor <> 0 Then
                    Dim mDef As New default_setting_t
                    If GetDefaultSettingByFloor(adoConnection, floor, mDef) Then
                        sSqlWhere = sSqlWhere & " AND it.default_setting_no=" & mDef.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mGetIoTList.returnstatus = 0
                        mGetIoTList.returndescription = "查無樓層資料"
                        Call WriteLogFile(smLogFilePath, "[G_03_GetIoTList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetIoTList))
                        Return JsonConvert.SerializeObject(mGetIoTList)
                    End If
                End If
                If status >= 0 And status <= 1 Then
                    sSqlWhere = sSqlWhere & " AND irt.status=" & status
                End If
                If name.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND it.name like '%" & name & "%'"
                End If
                If ip_address.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND it.ip_address like '%" & ip_address & "%'"
                End If
                If iot_type > 0 And iot_type < 6 Then
                    sSqlWhere = sSqlWhere & " AND irt.iot_type=" & iot_type
                End If
                If satrtdatetime.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND irt.created_t>='" & satrtdatetime & "'"
                End If
                If enddatetime.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND irt.created_t<='" & enddatetime & "'"
                End If
                sSql = "SELECT it.default_setting_no,it.name,irt.* FROM postpartumcenter.iot_t it 
	                    INNER JOIN postpartumcenter.iot_record_t irt 
                        ON ( it.no = irt.iot_no  ) WHERE 0=0 " & sSqlWhere & " ORDER BY irt.created_t LIMIT 500"
                Dim adoIot As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoIotDataSet As New DataSet
                Dim nIotCount As Int32
                adoIot.Fill(adoIotDataSet, "iot_t")
                nIotCount = adoIotDataSet.Tables("iot_t").Rows.Count
                Dim mIotlist As New List(Of Iot_recordModel)
                For ni = 0 To nIotCount - 1
                    Dim mNewDef As New default_setting_t
                    Dim bFlag As Boolean
                    bFlag = GetDefaultSetting(adoConnection, adoIotDataSet.Tables("iot_t").Rows(ni)("default_setting_no"), mNewDef)
                    Dim dTemp As DateTime = adoIotDataSet.Tables("iot_t").Rows(ni)("created_t")
                    mIotlist.Add(New Iot_recordModel() With {
                                    .floor = mNewDef.floor,
                                    .created_t = dTemp.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .ip_address = adoIotDataSet.Tables("iot_t").Rows(ni)("ip_address"),
                                    .name = adoIotDataSet.Tables("iot_t").Rows(ni)("name"),
                                    .iot_type = adoIotDataSet.Tables("iot_t").Rows(ni)("iot_type"),
                                    .return_value = adoIotDataSet.Tables("iot_t").Rows(ni)("return_value"),
                                    .status = adoIotDataSet.Tables("iot_t").Rows(ni)("status")
                                    })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetIoTList.returnstatus = 1
                mGetIoTList.returndescription = "成功"
                mGetIoTList.iot_record = mIotlist
                Call WriteLogFile(smLogFilePath, "[G_03_GetIoTList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetIoTList))
                Return JsonConvert.SerializeObject(mGetIoTList)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetIoTList.returnstatus = 0
                mGetIoTList.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[G_03_GetIoTList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetIoTList))
                Return JsonConvert.SerializeObject(mGetIoTList)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[G_03_GetIoTList]" & "[Exception] :" & "floor:" & floor & ";" & "status:" & status & ";" & "name:" & name & ";" & "ip_address:" & ip_address & "iot_type:" & iot_type & ";" & "satrtdatetime:" & satrtdatetime & ";" & "enddatetime:" & enddatetime & ";" & ex.Message)
            mGetIoTList.returnstatus = 0
            'mGetIoTList.returndescription = "取得環控監測資料異常 :" & ex.Message
            mGetIoTList.returndescription = "取得環控監測資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetIoTList)
        End Try
    End Function
    <WebMethod(Description:="取得體溫偵測設定資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function H_01_GetTemperature(floor As Int32, name As String, ip_address As String, temperature As Double, status As Int32) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetTemperature As New GetTemperatureModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[H_01_GetTemperature]" & "step1." & "[Input] :" & "floor:" & floor & ";" & "name:" & name & ";" & "ip_address:" & ip_address & ";" & "temperature:" & temperature & ";" & "status:" & status)
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                If floor <> 0 Then
                    Dim mDef As New default_setting_t
                    If GetDefaultSettingByFloor(adoConnection, floor, mDef) Then
                        sSqlWhere = sSqlWhere & " AND default_setting_no=" & mDef.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mGetTemperature.returnstatus = 0
                        mGetTemperature.returndescription = "查無樓層資料"
                        Call WriteLogFile(smLogFilePath, "[H_01_GetTemperature]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetTemperature))
                        Return JsonConvert.SerializeObject(mGetTemperature)
                    End If
                End If
                If name.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND name like '%" & name & "%'"
                End If
                If ip_address.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND ip_address like '%" & ip_address & "%'"
                End If
                If status >= 0 And status <= 1 Then
                    sSqlWhere = sSqlWhere & " AND status=" & status
                End If
                If temperature >= 20 Then
                    sSqlWhere = sSqlWhere & " AND temperature=" & temperature
                End If
                sSql = "SELECT * FROM thermal_t WHERE 0=0 " & sSqlWhere
                Dim adoTemperature As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoTemperatureDataSet As New DataSet
                Dim nTemperatureCount As Int32
                adoTemperature.Fill(adoTemperatureDataSet, "thermal_t")
                nTemperatureCount = adoTemperatureDataSet.Tables("thermal_t").Rows.Count
                Dim mTemperaturelist As New List(Of Temperature_listModel)
                For ni = 0 To nTemperatureCount - 1
                    Dim mNewDef As New default_setting_t
                    Dim bFlag As Boolean
                    bFlag = GetDefaultSetting(adoConnection, adoTemperatureDataSet.Tables("thermal_t").Rows(ni)("default_setting_no"), mNewDef)
                    mTemperaturelist.Add(New Temperature_listModel() With {
                                    .floor = mNewDef.floor,
                                    .name = adoTemperatureDataSet.Tables("thermal_t").Rows(ni)("name"),
                                    .ip_address = adoTemperatureDataSet.Tables("thermal_t").Rows(ni)("ip_address"),
                                    .temperature = adoTemperatureDataSet.Tables("thermal_t").Rows(ni)("temperature"),
                                    .status = adoTemperatureDataSet.Tables("thermal_t").Rows(ni)("status")
                                    })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetTemperature.returnstatus = 1
                mGetTemperature.returndescription = "成功"
                mGetTemperature.temperature_list = mTemperaturelist
                Call WriteLogFile(smLogFilePath, "[H_01_GetTemperature]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetTemperature))
                Return JsonConvert.SerializeObject(mGetTemperature)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetTemperature.returnstatus = 0
                mGetTemperature.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[H_01_GetTemperature]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetTemperature))
                Return JsonConvert.SerializeObject(mGetTemperature)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[H_01_GetTemperature]" & "[Exception] :" & "floor:" & floor & ";" & "name:" & name & ";" & "ip_address:" & ip_address & ";" & "temperature:" & temperature & ";" & "status:" & status & ";" & ex.Message)
            mGetTemperature.returnstatus = 0
            'mGetTemperature.returndescription = "取得體溫偵測設定資料異常 : " & ex.Message
            mGetTemperature.returndescription = "取得體溫偵測設定資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetTemperature)
        End Try
    End Function
    <WebMethod(Description:="編輯體溫偵測設定資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function H_02_SetTemperature(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[H_02_SetTemperature]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料"
                Call WriteLogFile(smLogFilePath, "[H_02_SetTemperature]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式"
                    Call WriteLogFile(smLogFilePath, "[H_02_SetTemperature]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得編輯資料
                Dim mSetTemperature As New SetTemperatureModel
                mSetTemperature.operatemode = objJoson("operatemode")
                mSetTemperature.floor = objJoson("floor")
                mSetTemperature.name = objJoson("name")
                mSetTemperature.ip_address = objJoson("ip_address")
                mSetTemperature.temperature = objJoson("temperature")
                mSetTemperature.status = objJoson("status")
                mSetTemperature.employee_sn = objJoson("employee_sn")
                '編輯資料
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim sSql As String = ""
                    Dim mNewDef As New default_setting_t
                    Dim bFlag As Boolean
                    bFlag = GetDefaultSettingByFloor(adoConnection, mSetTemperature.floor, mNewDef)
                    Dim mEmp As New employee_t
                    bFlag = GetEmployeeData(adoConnection, mSetTemperature.employee_sn, "", mEmp)
                    If mSetTemperature.operatemode = "U" Then
                        sSql = "SELECT * FROM thermal_t WHERE ip_address='" & mSetTemperature.ip_address & "'"
                    Else
                        sSql = "SELECT * FROM thermal_t WHERE no=0"
                    End If
                    Dim adoDaThermal As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsThermal As New DataSet
                    Dim adoDataRowThermal As DataRow
                    Dim adoCbThermal As New MySqlConnector.MySqlCommandBuilder(adoDaThermal)
                    adoDaThermal.Fill(adoDsThermal, "thermal_t")
                    Dim nThermalCnt As Long = adoDsThermal.Tables("thermal_t").Rows.Count
                    If mSetTemperature.operatemode = "C" Then
                        adoDaThermal.InsertCommand = adoCbThermal.GetInsertCommand()
                        adoDataRowThermal = adoDsThermal.Tables("thermal_t").NewRow
                        adoDataRowThermal("default_setting_no") = mNewDef.no
                        adoDataRowThermal("name") = mSetTemperature.name
                        adoDataRowThermal("ip_address") = mSetTemperature.ip_address
                        adoDataRowThermal("temperature") = mSetTemperature.temperature
                        adoDataRowThermal("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowThermal("status") = mSetTemperature.status
                        adoDataRowThermal("employee_num") = mEmp.no
                        adoDsThermal.Tables("thermal_t").Rows.Add(adoDataRowThermal)
                        adoDaThermal.Update(adoDsThermal.Tables("thermal_t"))
                        adoDsThermal.Tables("thermal_t").AcceptChanges()
                    ElseIf mSetTemperature.operatemode = "U" Then
                        Dim sUpdateSql As String = ""
                        Dim adoTraUpateCommand As New MySqlConnector.MySqlCommand
                        adoTraUpateCommand.Connection = adoConnection
                        adoTraUpateCommand.CommandTimeout = 0
                        sUpdateSql = "UPDATE thermal_t SET default_setting_no=" & mNewDef.no & ",name='" & mSetTemperature.name & "',ip_address='" & mSetTemperature.ip_address & "',temperature=" & mSetTemperature.temperature & ",modify_t='" & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") & "',status=" & mSetTemperature.status & ",employee_num='" & mEmp.no & "'  WHERE ip_address='" & mSetTemperature.ip_address & "'"
                        adoTraUpateCommand.CommandText = sUpdateSql
                        adoTraUpateCommand.ExecuteNonQuery()
                    End If
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If mSetTemperature.operatemode = "C" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料新增完成"
                    Else
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料更新完成"
                    End If
                    Call WriteLogFile(smLogFilePath, "[H_02_SetTemperature]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[H_02_SetTemperature]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[H_02_SetTemperature]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯體溫偵測設定資料異常 :" & ex.Message
            mReturn.returndescription = "編輯體溫偵測設定資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得體溫偵測異常資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function H_03_GetTemperatureErr(floor As Int32, name As String, ip_address As String, start_datetime As String, end_datetime As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetTemperatureErr As New GetTemperatureErr
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[H_03_GetTemperatureErr]" & "step1." & "[Input] :" & "floor:" & floor & ";" & "name:" & name & ";" & "ip_address:" & ip_address & ";" & "start_datetime:" & start_datetime & ";" & "end_datetime:" & end_datetime)
            If ip_address.Trim <> "" Then
                sSqlWhere = sSqlWhere & " AND trt.ip_address like '%" & ip_address & "%'"
            End If
            If start_datetime.Trim <> "" Then
                sSqlWhere = sSqlWhere & " AND trt.modify_t>='" & start_datetime & "'"
            End If
            If end_datetime.Trim <> "" Then
                sSqlWhere = sSqlWhere & " AND trt.modify_t<='" & end_datetime & "'"
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                'employee_t 取得 like no 資料
                sSql = "SELECT ip_address FROM thermal_t WHERE name like '%" & name.Trim & "%'"
                Dim adoEmp As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoEmpDataSet As New DataSet
                Dim nEmpCount As Int32
                adoEmp.Fill(adoEmpDataSet, "employee_t")
                nEmpCount = adoEmpDataSet.Tables("employee_t").Rows.Count
                If nEmpCount = 0 Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mGetTemperatureErr.returnstatus = 0
                    mGetTemperatureErr.returndescription = "查無體溫偵測器資料"
                    Call WriteLogFile(smLogFilePath, "[H_03_GetTemperatureErr]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetTemperatureErr))
                    Return JsonConvert.SerializeObject(mGetTemperatureErr)
                Else
                    Dim sTemp As String = ""
                    For ni = 0 To nEmpCount - 1
                        If ni = nEmpCount - 1 Then
                            sTemp = sTemp & "'" & adoEmpDataSet.Tables("employee_t").Rows(ni)("ip_address") & "'"
                        Else
                            sTemp = sTemp & "'" & adoEmpDataSet.Tables("employee_t").Rows(ni)("ip_address") & "'" & ","
                        End If
                    Next
                    sSqlWhere = sSqlWhere & " AND trt.ip_address in (" & sTemp & ")"
                End If
                sSql = "SELECT trt.*,dtrt.description FROM postpartumcenter.thermal_record_t trt 
	                    INNER JOIN postpartumcenter.desc_thermal_record_t dtrt 
                        ON ( trt.no = dtrt.thermal_reocrd_no )   WHERE 0=0 " & sSqlWhere & " ORDER BY dtrt.created_t LIMIT 500"
                Dim adoTemperature As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoTemperatureDataSet As New DataSet
                Dim nTemperatureCount As Int32
                adoTemperature.Fill(adoTemperatureDataSet, "thermal_t")
                nTemperatureCount = adoTemperatureDataSet.Tables("thermal_t").Rows.Count
                Dim mTemperaturelist As New List(Of TemperatureErr_listModel)
                For ni = 0 To nTemperatureCount - 1
                    Dim nTemp As New thermal_t
                    Dim bFlag As Boolean
                    bFlag = GetThermal(adoConnection, adoTemperatureDataSet.Tables("thermal_t").Rows(ni)("ip_address"), nTemp)
                    Dim mNewDef As New default_setting_t
                    bFlag = GetDefaultSetting(adoConnection, nTemp.default_setting_no, mNewDef)
                    Dim dTemp As DateTime = adoTemperatureDataSet.Tables("thermal_t").Rows(ni)("modify_t")
                    mTemperaturelist.Add(New TemperatureErr_listModel() With {
                                    .thermal_reocrd_no = adoTemperatureDataSet.Tables("thermal_t").Rows(ni)("no"),
                                    .floor = mNewDef.floor,
                                    .name = nTemp.name,
                                    .ip_address = adoTemperatureDataSet.Tables("thermal_t").Rows(ni)("ip_address"),
                                    .created_t = dTemp.ToString("yyyy-MM-dd HH:mm:ss"),
                                    .check_status = adoTemperatureDataSet.Tables("thermal_t").Rows(ni)("check_status"),
                                    .description = adoTemperatureDataSet.Tables("thermal_t").Rows(ni)("description")
                                    })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                If nTemperatureCount = 0 Then
                    mGetTemperatureErr.returnstatus = 0
                    mGetTemperatureErr.returndescription = "查無體溫偵測異常資料"
                Else
                    mGetTemperatureErr.returnstatus = 1
                    mGetTemperatureErr.returndescription = "成功"
                    mGetTemperatureErr.temperatureErr_list = mTemperaturelist
                End If
                Call WriteLogFile(smLogFilePath, "[H_03_GetTemperatureErr]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetTemperatureErr))
                Return JsonConvert.SerializeObject(mGetTemperatureErr)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetTemperatureErr.returnstatus = 0
                mGetTemperatureErr.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[H_03_GetTemperatureErr]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetTemperatureErr))
                Return JsonConvert.SerializeObject(mGetTemperatureErr)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[H_03_GetTemperatureErr]" & "[Exception] :" & "floor:" & floor & ";" & "name:" & name & ";" & "ip_address:" & ip_address & ";" & "start_datetime:" & start_datetime & ";" & "end_datetime:" & end_datetime & ";" & ex.Message)
            mGetTemperatureErr.returnstatus = 0
            'mGetTemperatureErr.returndescription = "取得體溫偵測異常資料異常 :" & ex.Message
            mGetTemperatureErr.returndescription = "取得體溫偵測異常資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetTemperatureErr)
        End Try
    End Function
    <WebMethod(Description:="編輯體溫偵測異常備註資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function H_04_SetTemperatureErr(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[H_04_SetTemperatureErr]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料"
                Call WriteLogFile(smLogFilePath, "[H_04_SetTemperatureErr]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式"
                    Call WriteLogFile(smLogFilePath, "[H_04_SetTemperatureErr]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得編輯資料
                Dim mSetTemperatureErr As New SetTemperatureErrModel
                mSetTemperatureErr.operatemode = objJoson("operatemode")
                mSetTemperatureErr.thermal_reocrd_no = objJoson("thermal_reocrd_no")
                mSetTemperatureErr.name = objJoson("name")
                mSetTemperatureErr.ip_address = objJoson("ip_address")
                mSetTemperatureErr.description = objJoson("description")
                mSetTemperatureErr.employee_sn = objJoson("employee_sn")
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim sSql As String = ""
                    Dim bFlag As Boolean
                    Dim mEmp As New employee_t
                    bFlag = GetEmployeeData(adoConnection, mSetTemperatureErr.employee_sn, "", mEmp)
                    Dim mTemp As New thermal_t
                    bFlag = GetThermal(adoConnection, mSetTemperatureErr.ip_address, mTemp)
                    If mSetTemperatureErr.operatemode = "U" Then
                        sSql = "SELECT * FROM desc_thermal_record_t WHERE thermal_reocrd_no=" & mSetTemperatureErr.thermal_reocrd_no
                    Else
                        sSql = "SELECT * FROM desc_thermal_record_t WHERE no=0"
                    End If
                    Dim adoDaThermal As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsThermal As New DataSet
                    Dim adoDataRowThermal As DataRow
                    Dim adoCbThermal As New MySqlConnector.MySqlCommandBuilder(adoDaThermal)
                    adoDaThermal.Fill(adoDsThermal, "thermal_t")
                    Dim nThermalCnt As Long = adoDsThermal.Tables("thermal_t").Rows.Count
                    If mSetTemperatureErr.operatemode = "C" Then
                        adoDaThermal.InsertCommand = adoCbThermal.GetInsertCommand()
                        adoDataRowThermal = adoDsThermal.Tables("thermal_t").NewRow
                        adoDataRowThermal("description") = mSetTemperatureErr.description
                        adoDataRowThermal("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowThermal("employee_num") = mEmp.no
                        adoDataRowThermal("thermal_reocrd_no") = mTemp.no
                        adoDsThermal.Tables("thermal_t").Rows.Add(adoDataRowThermal)
                        adoDaThermal.Update(adoDsThermal.Tables("thermal_t"))
                        adoDsThermal.Tables("thermal_t").AcceptChanges()
                    ElseIf mSetTemperatureErr.operatemode = "U" Then
                        adoDaThermal.UpdateCommand = adoCbThermal.GetUpdateCommand
                        adoDataRowThermal = adoDsThermal.Tables("thermal_t").Rows(0)
                        adoDataRowThermal("description") = mSetTemperatureErr.description
                        adoDataRowThermal("employee_num") = mEmp.no
                        adoDaThermal.Update(adoDsThermal.Tables("thermal_t"))
                        adoDsThermal.Tables("thermal_t").AcceptChanges()
                    End If
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If mSetTemperatureErr.operatemode = "C" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料新增完成"
                    Else
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料更新完成"
                    End If
                    Call WriteLogFile(smLogFilePath, "[H_04_SetTemperatureErr]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[H_04_SetTemperatureErr]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[H_04_SetTemperatureErr]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯體溫偵測異常備註資料異常 :" & ex.Message
            mReturn.returndescription = "編輯體溫偵測異常備註資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="寶寶APP-取得燈號資訊")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function I_01_GetAppRoomLight(room_no As String, mama_id As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mRoomLight As New GetAPPRoomLightModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Dim sUserHostIP As String = HttpContext.Current.Request.UserHostAddress
            'Dim sUserHostIP As String = HttpContext.Current.Request.ServerVariables("HTTP_X_FORWARDED_FOR")
            Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step1." & "[Input] :" & sUserHostIP & ";" & "room_no:" & room_no & ";" & "mama_id:" & mama_id)
            'If String.IsNullOrEmpty(sUserHostIP) Or Left(sUserHostIP, 2) <> "10" Then
            '    mRoomLight.returnstatus = 0
            '    mRoomLight.returndescription = sUserHostIP & ":" & "非館內網路,不可使用寶寶APP"
            '    Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
            '    Return JsonConvert.SerializeObject(mRoomLight)
            'Else
            '    Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
            'End If

            If String.IsNullOrEmpty(room_no) Then
                mRoomLight.returnstatus = 0
                mRoomLight.returndescription = "查詢條件錯誤，請輸入查詢條件"
                Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                Return JsonConvert.SerializeObject(mRoomLight)
            Else
                If String.IsNullOrEmpty(room_no) Then
                    mRoomLight.returnstatus = 0
                    mRoomLight.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                    Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                    Return JsonConvert.SerializeObject(mRoomLight)
                End If
                If String.IsNullOrEmpty(mama_id) Then
                    mRoomLight.returnstatus = 0
                    mRoomLight.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號"
                    Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                    Return JsonConvert.SerializeObject(mRoomLight)
                End If
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim mMamaData As New customer_mama_t
                    '取得媽媽資料
                    If GetCustomerMamaByAPP(adoConnection, mama_id, mMamaData) = False Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomLight.returnstatus = 0
                        mRoomLight.returndescription = "查無入住者資料"
                        Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                        Return JsonConvert.SerializeObject(mRoomLight)
                    End If
                    '房間設定資料
                    Dim mRoomSet As New room_list_t
                    If GetRoom(adoConnection, room_no, mRoomSet) = False Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomLight.returnstatus = 0
                        mRoomLight.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                        Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                        Return JsonConvert.SerializeObject(mRoomLight)
                    End If
                    Dim mMamaRoom As New customer_mama_t
                    If GetCustomerMamaByIdRoom(adoConnection, mama_id, mRoomSet.no, mMamaRoom) = False Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomLight.returnstatus = 0
                        mRoomLight.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                        Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                        Return JsonConvert.SerializeObject(mRoomLight)
                    End If
                    If mMamaRoom.stay_in_a_hotel = 2 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomLight.returnstatus = 0
                        mRoomLight.returndescription = "媽媽尚未入住"
                        Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                        Return JsonConvert.SerializeObject(mRoomLight)
                    ElseIf mMamaRoom.stay_in_a_hotel = 3 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomLight.returnstatus = 0
                        mRoomLight.returndescription = "媽媽已出住"
                        Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                        Return JsonConvert.SerializeObject(mRoomLight)
                    ElseIf mMamaRoom.stay_in_a_hotel = 0 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomLight.returnstatus = 0
                        mRoomLight.returndescription = "該房間為空房"
                        Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                        Return JsonConvert.SerializeObject(mRoomLight)
                    End If
                    '取得房間編號
                    Dim mRoom As New room_list_t
                    If GetRoom(adoConnection, room_no, mRoom) Then
                        sSql = "SELECT * FROM room_light_setting_t WHERE room_list_no=" & mRoom.no
                        Dim adoRoomLight As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoRoomLightDataSet As New DataSet
                        Dim nRoomLightCount As Int32
                        adoRoomLight.Fill(adoRoomLightDataSet, "room_light_setting_t")
                        nRoomLightCount = adoRoomLightDataSet.Tables("room_light_setting_t").Rows.Count
                        Dim mRoomlightlist As New List(Of APProomlightlistModel)
                        For ni = 0 To nRoomLightCount - 1
                            '取得燈號狀態資訊
                            Dim mLightSet As New light_setting_t
                            Dim bFalgLight As Boolean
                            bFalgLight = GetLightSetting(adoConnection, adoRoomLightDataSet.Tables("room_light_setting_t").Rows(ni)("light_setting_no"), mLightSet)
                            '寫入回傳資料
                            Dim mEmp As New employee_t
                            Dim mMama As New customer_mama_t
                            Dim bFlag As Boolean
                            bFlag = GetEmployeeData(adoConnection, adoRoomLightDataSet.Tables("room_light_setting_t").Rows(ni)("employee_num"), mEmp)
                            If mLightSet.code = 4 Or mLightSet.code = 7 Or mLightSet.code = 9 Then
                                mRoomlightlist.Add(New APProomlightlistModel() With {
                                                                .room_no = mRoom.room_no,
                                                                .roomstatus_code = mLightSet.code,
                                                                .roomstatus_name = mLightSet.name,
                                                                .light_status = adoRoomLightDataSet.Tables("room_light_setting_t").Rows(ni)("status")
                                                                })
                            End If
                        Next
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomLight.returnstatus = 1
                        mRoomLight.returndescription = "成功"
                        mRoomLight.roomlightlist = mRoomlightlist
                        Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                        Return JsonConvert.SerializeObject(mRoomLight)
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mRoomLight.returnstatus = 0
                        mRoomLight.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                        Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                        Return JsonConvert.SerializeObject(mRoomLight)
                    End If
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mRoomLight.returnstatus = 0
                    mRoomLight.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mRoomLight))
                    Return JsonConvert.SerializeObject(mRoomLight)
                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[I_01_GetAppRoomLight]" & "[Exception] :" & "room_no:" & room_no & ";" & "mama_id:" & mama_id & ";" & ex.Message)
            mRoomLight.returnstatus = 0
            'mRoomLight.returndescription = "寶寶APP-取得燈號資訊異常 :" & ex.Message
            mRoomLight.returndescription = "寶寶APP-取得燈號資訊異常 : 請聯絡維護工程師" & ex.Message
            Return JsonConvert.SerializeObject(mRoomLight)
        End Try
    End Function
    <WebMethod(Description:="寶寶APP-編輯燈號資訊")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function I_02_SetAppRoomLight(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[I_02_SetAppRoomLight]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料"
                Call WriteLogFile(smLogFilePath, "[I_02_SetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                '判斷編輯動作
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式"
                    Call WriteLogFile(smLogFilePath, "[I_02_SetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '判斷欄位合理性
                If String.IsNullOrEmpty(objJoson("room_no")) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                    Call WriteLogFile(smLogFilePath, "[I_02_SetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If String.IsNullOrEmpty(objJoson("mama_id")) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號"
                    Call WriteLogFile(smLogFilePath, "[I_02_SetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得編輯資料
                Dim mSetRoomLight As New SetAPPRoomLightModel
                mSetRoomLight.operatemode = objJoson("operatemode")
                'mSetRoomLight.room_no = decode(objJoson("room_no"))
                'mSetRoomLight.mama_id = decode(objJoson("mama_id"))
                mSetRoomLight.room_no = objJoson("room_no")
                mSetRoomLight.mama_id = objJoson("mama_id")
                mSetRoomLight.roomstatus_code = objJoson("roomstatus_code")
                mSetRoomLight.status = objJoson("status")
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim mMama As New customer_mama_t
                    '取得媽媽資料
                    If GetCustomerMamaByAPP(adoConnection, mSetRoomLight.mama_id, mMama) = False Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無入住者資料"
                        Call WriteLogFile(smLogFilePath, "[I_02_SetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    '房間設定資料
                    Dim mRoomSet As New room_list_t
                    If GetRoom(adoConnection, mSetRoomLight.room_no, mRoomSet) = False Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                        Call WriteLogFile(smLogFilePath, "[I_02_SetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    Dim mLightSet As New light_setting_t
                    Dim nLightCnt As Int32 = 0
                    If GetLightSettingByCode(adoConnection, mSetRoomLight.roomstatus_code, mLightSet) Then
                        If mLightSet.light_type = 1 Then
                            nLightCnt = nLightCnt + 1
                        End If
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無燈號狀態"
                        Call WriteLogFile(smLogFilePath, "[I_02_SetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If nLightCnt > 1 Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "房間狀態錯誤(房門燈號)，請設定一個房間狀態(房門燈號)"
                        Call WriteLogFile(smLogFilePath, "[I_02_SetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    '將要room_light_setting_t修正的房間先設為OFF
                    Dim sUpdateSql As String = ""
                    Dim adoTraUpateCommand As New MySqlConnector.MySqlCommand
                    adoTraUpateCommand.Connection = adoConnection
                    adoTraUpateCommand.CommandTimeout = 0
                    If mSetRoomLight.roomstatus_code <> 9 Then
                        sUpdateSql = "UPDATE room_light_setting_t SET status=0 WHERE room_list_no =" & mRoomSet.no & " AND light_setting_no in (1,2,3,4,7)"
                    Else
                        sUpdateSql = "UPDATE room_light_setting_t SET status=0 WHERE room_list_no =" & mRoomSet.no & " AND light_setting_no = 9 "
                    End If
                    adoTraUpateCommand.CommandText = sUpdateSql
                    adoTraUpateCommand.ExecuteNonQuery()
                    '設定Page_ReFresh 0 不用重整(off)  1 頁面重整(on)
                    sUpdateSql = "UPDATE refresh_page_t SET refresh_status=1,modify_t='" & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") & "' WHERE refresh_type =1"
                    adoTraUpateCommand.CommandText = sUpdateSql
                    adoTraUpateCommand.ExecuteNonQuery()
                    adoTraUpateCommand.Dispose()
                    adoTraUpateCommand = Nothing
                    Call GetLightSettingByCode(adoConnection, mSetRoomLight.roomstatus_code, mLightSet)
                    Dim sSql As String
                    Dim sReturn As String = ""
                    '房號燈設定 呼叫燈號控制 
                    If mSetRoomLight.status = 1 Then
                        sSql = "SELECT * FROM room_light_setting_t WHERE light_setting_no =" & mLightSet.no & " AND room_list_no=" & mRoomSet.no
                        Dim adoDaRoomLight As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsRoomLight As New DataSet
                        Dim adoDataRowRoomLight As DataRow
                        Dim adoCbRoomLight As New MySqlConnector.MySqlCommandBuilder(adoDaRoomLight)
                        adoDaRoomLight.Fill(adoDsRoomLight, "room_light_setting_t")
                        Dim nRoomLightCnt As Long = adoDsRoomLight.Tables("room_light_setting_t").Rows.Count
                        Call wsWeakControl.A01_SetDoorlight(adoDsRoomLight.Tables("room_light_setting_t").Rows(0)("ip_address"), mLightSet.r, mLightSet.g, mLightSet.b, 50)
                        If smForeignMode <> "DEV" Then
                            If mLightSet.light_type = 1 Then
                                Select Case mLightSet.no
                                    Case 1
                                        Call SetLightStatus(smForeignUrl, mSetRoomLight.room_no, "02", sReturn)
                                    Case 2
                                        Call SetLightStatus(smForeignUrl, mSetRoomLight.room_no, "01", sReturn)
                                    Case 3
                                        Call SetLightStatus(smForeignUrl, mSetRoomLight.room_no, "03", sReturn)
                                    Case 4
                                        Call SetLightStatus(smForeignUrl, mSetRoomLight.room_no, "04", sReturn)
                                    Case 7
                                        Call SetLightStatus(smForeignUrl, mSetRoomLight.room_no, "05", sReturn)
                                End Select
                            End If
                        End If
                        '資料編輯
                        adoDaRoomLight.UpdateCommand = adoCbRoomLight.GetUpdateCommand
                        adoDataRowRoomLight = adoDsRoomLight.Tables("room_light_setting_t").Rows(0)
                        adoDataRowRoomLight("status") = mSetRoomLight.status
                        adoDataRowRoomLight("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowRoomLight("customer_mama_no") = mMama.no
                        adoDaRoomLight.Update(adoDsRoomLight.Tables("room_light_setting_t"))
                        adoDsRoomLight.Tables("room_light_setting_t").AcceptChanges()
                        'APP 緊急求救 ON
                        If mSetRoomLight.roomstatus_code = 9 Then
                            Dim mPbxMap As New pbx_map_t
                            If GetPbxMapByRoomNo(adoConnection, mRoomSet.no, mPbxMap) Then
                                sSql = "SELECT * FROM pbx_urgent_t WHERE no=0"
                                Dim adoDaAcc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoDsAcc As New DataSet
                                Dim adoDataRowAcc As DataRow
                                Dim dTemp As DateTime = DateTime.Now
                                Dim adoCbAcc As New MySqlConnector.MySqlCommandBuilder(adoDaAcc)
                                adoDaAcc.Fill(adoDsAcc, "Acc")
                                adoDaAcc.InsertCommand = adoCbAcc.GetInsertCommand()
                                adoDataRowAcc = adoDsAcc.Tables("Acc").NewRow
                                adoDataRowAcc("ext_num") = mPbxMap.ext_num
                                adoDataRowAcc("ip_address") = mPbxMap.ip_address
                                adoDataRowAcc("event_status") = 1
                                adoDataRowAcc("alarm_status") = 1
                                adoDataRowAcc("created_t") = dTemp.ToString("yyyy-MM-dd HH:mm:ss")
                                adoDataRowAcc("closed_t") = "1911-01-01"
                                adoDsAcc.Tables("Acc").Rows.Add(adoDataRowAcc)
                                adoDaAcc.Update(adoDsAcc.Tables("Acc"))
                                adoDsAcc.Tables("Acc").AcceptChanges()
                            End If
                        End If
                        '新增備註資料
                        sSql = "SELECT * FROM desc_room_light_setting_t WHERE no = 0"
                        Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsDesc As New DataSet
                        Dim adoDataRowDesc As DataRow
                        Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                        adoDaDesc.Fill(adoDsDesc, "desc_room_light_setting_t")
                        adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                        adoDataRowDesc = adoDsDesc.Tables("desc_room_light_setting_t").NewRow
                        adoDataRowDesc("description") = mSetRoomLight.room_no & "APP 更新燈號;" & "燈號:" & mLightSet.name & ";前端回傳狀態" & sReturn
                        adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowDesc("employee_num") = 1
                        adoDataRowDesc("room_light_setting_no") = mLightSet.no
                        adoDsDesc.Tables("desc_room_light_setting_t").Rows.Add(adoDataRowDesc)
                        adoDaDesc.Update(adoDsDesc.Tables("desc_room_light_setting_t"))
                        adoDsDesc.Tables("desc_room_light_setting_t").AcceptChanges()
                    Else
                        sSql = "SELECT * FROM room_light_setting_t WHERE light_setting_no =1 AND room_list_no=" & mRoomSet.no
                        Dim adoDaRoomLight As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsRoomLight As New DataSet
                        Dim adoDataRowRoomLight As DataRow
                        Dim adoCbRoomLight As New MySqlConnector.MySqlCommandBuilder(adoDaRoomLight)
                        adoDaRoomLight.Fill(adoDsRoomLight, "room_light_setting_t")
                        Dim nRoomLightCnt As Long = adoDsRoomLight.Tables("room_light_setting_t").Rows.Count
                        If smForeignMode <> "DEV" Then
                            Call SetLightStatus(smForeignUrl, mSetRoomLight.room_no, "02", sReturn)
                        End If
                        Dim mLightSetCancal As New light_setting_t
                        Call GetLightSettingByCode(adoConnection, 1, mLightSetCancal)
                        Call wsWeakControl.A01_SetDoorlight(adoDsRoomLight.Tables("room_light_setting_t").Rows(0)("ip_address"), mLightSetCancal.r, mLightSetCancal.g, mLightSetCancal.b, 50)
                        '資料編輯
                        adoDaRoomLight.UpdateCommand = adoCbRoomLight.GetUpdateCommand
                        adoDataRowRoomLight = adoDsRoomLight.Tables("room_light_setting_t").Rows(0)
                        adoDataRowRoomLight("status") = 1
                        adoDataRowRoomLight("modify_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowRoomLight("customer_mama_no") = mMama.no
                        adoDaRoomLight.Update(adoDsRoomLight.Tables("room_light_setting_t"))
                        adoDsRoomLight.Tables("room_light_setting_t").AcceptChanges()
                        'APP 緊急求救 OFF
                        If mSetRoomLight.roomstatus_code = 9 Then
                            Dim mPbxMap As New pbx_map_t
                            If GetPbxMapByRoomNo(adoConnection, mRoomSet.no, mPbxMap) Then
                                sSql = "SELECT * FROM pbx_urgent_t WHERE ext_num='" & mPbxMap.ext_num.Trim & "' AND closed_t='1911-01-01 00:00:00' AND (event_status=1 OR alarm_status=1 )"
                                Dim adoDaAcc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoDsAcc As New DataSet
                                Dim adoDataRowAcc As DataRow
                                Dim dTemp As DateTime = DateTime.Now
                                Dim adoCbAcc As New MySqlConnector.MySqlCommandBuilder(adoDaAcc)
                                adoDaAcc.Fill(adoDsAcc, "Acc")
                                Dim nPbxCnt As Long = adoDsAcc.Tables("Acc").Rows.Count
                                For ni = 0 To nPbxCnt - 1
                                    adoDaAcc.UpdateCommand = adoCbAcc.GetUpdateCommand()
                                    adoDataRowAcc = adoDsAcc.Tables("Acc").Rows(ni)
                                    adoDataRowAcc("event_status") = 0
                                    adoDataRowAcc("alarm_status") = 0
                                    adoDataRowAcc("closed_t") = dTemp.ToString("yyyy-MM-dd HH:mm:ss")
                                    adoDaAcc.Update(adoDsAcc.Tables("Acc"))
                                    adoDsAcc.Tables("Acc").AcceptChanges()
                                    '新增APP緊急求救備註
                                    sSql = "SELECT * FROM desc_pbx_urgent_t WHERE no = 0"
                                    Dim adoDapbxDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                    Dim adoDspbxDesc As New DataSet
                                    Dim adoDataRowpbxDesc As DataRow
                                    Dim adoCbpbxDesc As New MySqlConnector.MySqlCommandBuilder(adoDapbxDesc)
                                    adoDapbxDesc.Fill(adoDspbxDesc, "desc_pbx_urgent_t")
                                    adoDapbxDesc.InsertCommand = adoCbpbxDesc.GetInsertCommand()
                                    adoDataRowpbxDesc = adoDspbxDesc.Tables("desc_pbx_urgent_t").NewRow
                                    adoDataRowpbxDesc("description") = mSetRoomLight.room_no & "APP 緊急求救 OFF;" & "分機:" & mPbxMap.ext_num
                                    adoDataRowpbxDesc("created_t") = dTemp.ToString("yyyy-MM-dd HH:mm:ss")
                                    adoDataRowpbxDesc("employee_num") = 1
                                    adoDataRowpbxDesc("pbx_urgent_no") = adoDataRowAcc("no")
                                    adoDspbxDesc.Tables("desc_pbx_urgent_t").Rows.Add(adoDataRowpbxDesc)
                                    adoDapbxDesc.Update(adoDspbxDesc.Tables("desc_pbx_urgent_t"))
                                    adoDspbxDesc.Tables("desc_pbx_urgent_t").AcceptChanges()
                                Next
                            End If
                        End If
                        '新增備註資料
                        sSql = "SELECT * FROM desc_room_light_setting_t WHERE no = 0"
                        Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsDesc As New DataSet
                        Dim adoDataRowDesc As DataRow
                        Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                        adoDaDesc.Fill(adoDsDesc, "desc_room_light_setting_t")
                        adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                        adoDataRowDesc = adoDsDesc.Tables("desc_room_light_setting_t").NewRow
                        adoDataRowDesc("description") = mSetRoomLight.room_no & "APP 取消燈號;" & "燈號:" & mLightSet.name & ";前端回傳狀態" & sReturn
                        adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowDesc("employee_num") = 1
                        adoDataRowDesc("room_light_setting_no") = mLightSet.no
                        adoDsDesc.Tables("desc_room_light_setting_t").Rows.Add(adoDataRowDesc)
                        adoDaDesc.Update(adoDsDesc.Tables("desc_room_light_setting_t"))
                        adoDsDesc.Tables("desc_room_light_setting_t").AcceptChanges()
                    End If
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 1
                    mReturn.returndescription = "資料編輯完成"
                    Call WriteLogFile(smLogFilePath, "[I_02_SetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[I_02_SetAppRoomLight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[I_02_SetAppRoomLight]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "寶寶APP-編輯燈號資訊異常 :" & ex.Message
            mReturn.returndescription = "寶寶APP-編輯燈號資訊異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="寶寶APP-取得寶寶視訊資訊")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function I_03_GetBabyCamera(room_no As String, mama_id As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mBabyCamera As New GetAPPBabyCameraModel
        Dim sCustomerReturn As String = ""
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[I_03_GetBabyCamera]" & "step1." & "[Input] :" & "room_no:" & room_no & ";" & "mama_id:" & mama_id)
            If String.IsNullOrEmpty(room_no) Then
                mBabyCamera.returnstatus = 0
                mBabyCamera.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                Call WriteLogFile(smLogFilePath, "[I_03_GetBabyCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyCamera))
                Return JsonConvert.SerializeObject(mBabyCamera)
            End If
            If String.IsNullOrEmpty(mama_id) Then
                mBabyCamera.returnstatus = 0
                mBabyCamera.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號"
                Call WriteLogFile(smLogFilePath, "[I_03_GetBabyCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyCamera))
                Return JsonConvert.SerializeObject(mBabyCamera)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                Dim mMama As New customer_mama_t
                '取得媽媽資料
                If GetCustomerMamaByAPP(adoConnection, mama_id, mMama) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyCamera.returnstatus = 0
                    mBabyCamera.returndescription = "查無入住者資料"
                    Call WriteLogFile(smLogFilePath, "[I_03_GetBabyCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyCamera))
                    Return JsonConvert.SerializeObject(mBabyCamera)
                End If
                '房間設定資料
                Dim mRoomSet As New room_list_t
                If GetRoom(adoConnection, room_no, mRoomSet) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyCamera.returnstatus = 0
                    mBabyCamera.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                    Call WriteLogFile(smLogFilePath, "[I_03_GetBabyCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyCamera))
                    Return JsonConvert.SerializeObject(mBabyCamera)
                End If
                Dim mMamaRoom As New customer_mama_t
                If GetCustomerMamaByIdRoom(adoConnection, mama_id, mRoomSet.no, mMamaRoom) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyCamera.returnstatus = 0
                    mBabyCamera.returndescription = "房間號碼錯誤，請輸入正確房間號碼"
                    Call WriteLogFile(smLogFilePath, "[I_03_GetBabyCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyCamera))
                    Return JsonConvert.SerializeObject(mBabyCamera)
                End If
                If mMamaRoom.stay_in_a_hotel = 2 Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyCamera.returnstatus = 0
                    mBabyCamera.returndescription = "媽媽尚未入住"
                    Call WriteLogFile(smLogFilePath, "[I_03_GetBabyCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyCamera))
                    Return JsonConvert.SerializeObject(mBabyCamera)
                ElseIf mMamaRoom.stay_in_a_hotel = 3 Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyCamera.returnstatus = 0
                    mBabyCamera.returndescription = "媽媽已出住"
                    Call WriteLogFile(smLogFilePath, "[I_03_GetBabyCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyCamera))
                    Return JsonConvert.SerializeObject(mBabyCamera)
                ElseIf mMamaRoom.stay_in_a_hotel = 0 Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyCamera.returnstatus = 0
                    mBabyCamera.returndescription = "該房間為空房"
                    Call WriteLogFile(smLogFilePath, "[I_03_GetBabyCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyCamera))
                    Return JsonConvert.SerializeObject(mBabyCamera)
                End If
                Dim Babycamer(3) As String
                For nj = 0 To 3
                    Babycamer(nj) = ""
                Next
                '取得寶寶視訊串流
                sSql = "SELECT * FROM customer_baby_t WHERE customer_mama_no=" & mMama.no
                Dim adoBaby As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoBabyDataSet As New DataSet
                Dim nBabyCount As Int32
                adoBaby.Fill(adoBabyDataSet, "customer_baby_t")
                nBabyCount = adoBabyDataSet.Tables("customer_baby_t").Rows.Count
                Dim bFlag As Boolean
                Dim sStartTime As String = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                '取得前端寶寶資料
                Dim mAPPBabyList As New List(Of APPbabydatalisttModel)
                If smForeignMode <> "DEV" Then
                    If GetMamaBabyData(smForeignUrl, mama_id, sCustomerReturn) Then '連接前端資料
                        Dim objJoson As JObject
                        objJoson = JsonConvert.DeserializeObject(Of JObject)(sCustomerReturn)
                        If objJoson("msgCode").ToString = "00" Then
                            Dim mBabyList As New List(Of List_babyModel)
                            mBabyList = JsonConvert.DeserializeObject(Of List(Of List_babyModel))(objJoson("babyArr").ToString)
                            If mBabyList.Count > 0 Then
                                For nk = 0 To mBabyList.Count - 1
                                    If mBabyList(nk).babyId <> "00" Then
                                        Dim mBaby As New customer_baby_t
                                        Dim mCamera As New camera_t
                                        Dim mRtsp As New room_rtsp_t
                                        Dim nGender As Int32 = 0 '0 = male ,1 = female
                                        If mBabyList(nk).gender.Trim = "女" Then
                                            nGender = 1
                                        End If
                                        bFlag = GetBabyData(adoConnection, mMama.no, mBabyList(nk).name, mBaby)
                                        bFlag = GetCamera(adoConnection, mBaby.camera_no, mCamera)
                                        bFlag = GetRtsp(adoConnection, mCamera.ip_address, mRtsp)

                                        If String.IsNullOrEmpty(mRtsp.camws) Then
                                            mBabyCamera.returnstatus = 0
                                            mBabyCamera.returndescription = "前端寶寶暱稱與平台寶寶暱稱不一致,請確認!?"
                                            Call WriteLogFile(smLogFilePath, "[I_03_GetBabyCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyCamera))
                                            Return JsonConvert.SerializeObject(mBabyCamera)
                                        End If

                                        mAPPBabyList.Add(New APPbabydatalisttModel() With {
                                                .name = mBabyList(nk).name,
                                                .gender = nGender,
                                                .birthday = mBabyList(nk).birthday,
                                                .title = mBabyList(nk).title,
                                                .birthweight = mBabyList(nk).birthweight,
                                                .peeNum = mBabyList(nk).peeNum,
                                                .pooNum = mBabyList(nk).pooNum,
                                                .mamaFeed = mBabyList(nk).mamaFeed,
                                                .breastmilk = mBabyList(nk).breastmilk,
                                                .formulamilk = mBabyList(nk).formulamilk,
                                                .temperature = mBabyList(nk).temperature,
                                                .weight = mBabyList(nk).weight,
                                                .jaundice = mBabyList(nk).jaundice,
                                                .babycamera = mRtsp.camws
                                                })
                                    End If
                                Next
                            End If
                        Else
                            For nl = 0 To nBabyCount - 1
                                Dim mCamera As New camera_t
                                Dim mRtsp As New room_rtsp_t
                                bFlag = GetCamera(adoConnection, adoBabyDataSet.Tables("customer_baby_t").Rows(nl)("camera_no"), mCamera)
                                bFlag = GetRtsp(adoConnection, mCamera.ip_address, mRtsp)
                                mAPPBabyList.Add(New APPbabydatalisttModel() With {
                                                .name = adoBabyDataSet.Tables("customer_baby_t").Rows(nl)("name"),
                                                .gender = adoBabyDataSet.Tables("customer_baby_t").Rows(nl)("gender"),
                                                .birthday = adoBabyDataSet.Tables("customer_baby_t").Rows(nl)("birthday"),
                                                .title = "",
                                                .birthweight = "",
                                                .peeNum = "",
                                                .pooNum = "",
                                                .mamaFeed = "",
                                                .breastmilk = "",
                                                .formulamilk = "",
                                                .temperature = "",
                                                .weight = "",
                                                .jaundice = "",
                                                .babycamera = mRtsp.camws
                                                })
                            Next
                        End If
                        '新增備註
                        sSql = "SELECT * FROM desc_customer_mama_t WHERE no = 0"
                        Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsDesc As New DataSet
                        Dim adoDataRowDesc As DataRow
                        Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                        adoDaDesc.Fill(adoDsDesc, "desc_customer_mama_t")
                        adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                        adoDataRowDesc = adoDsDesc.Tables("desc_customer_mama_t").NewRow
                        If objJoson("msgCode").ToString = "00" Then
                            adoDataRowDesc("description") = sStartTime & ";" & room_no & ";" & mama_id & ";00" & ";" & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        Else
                            adoDataRowDesc("description") = sStartTime & ";" & room_no & ";" & mama_id & ";" & sCustomerReturn & "; " & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        End If
                        adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowDesc("customer_mama_no") = mMama.no
                        adoDataRowDesc("employee_num") = 1
                        adoDsDesc.Tables("desc_customer_mama_t").Rows.Add(adoDataRowDesc)
                        adoDaDesc.Update(adoDsDesc.Tables("desc_customer_mama_t"))
                        adoDsDesc.Tables("desc_customer_mama_t").AcceptChanges()
                    Else
                        For nm = 0 To nBabyCount - 1
                            Dim mCamera As New camera_t
                            Dim mRtsp As New room_rtsp_t
                            bFlag = GetCamera(adoConnection, adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("camera_no"), mCamera)
                            bFlag = GetRtsp(adoConnection, mCamera.ip_address, mRtsp)
                            mAPPBabyList.Add(New APPbabydatalisttModel() With {
                                            .name = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("name"),
                                            .gender = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("gender"),
                                            .birthday = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("birthday"),
                                            .title = "",
                                            .birthweight = "",
                                            .peeNum = "",
                                            .pooNum = "",
                                            .mamaFeed = "",
                                            .breastmilk = "",
                                            .formulamilk = "",
                                            .temperature = "",
                                            .weight = "",
                                            .jaundice = "",
                                            .babycamera = mRtsp.camws
                                            })
                        Next
                        '新增備註
                        sSql = "SELECT * FROM desc_customer_mama_t WHERE no = 0"
                        Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsDesc As New DataSet
                        Dim adoDataRowDesc As DataRow
                        Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                        adoDaDesc.Fill(adoDsDesc, "desc_customer_mama_t")
                        adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                        adoDataRowDesc = adoDsDesc.Tables("desc_customer_mama_t").NewRow
                        adoDataRowDesc("description") = sStartTime & ";" & room_no & ";" & mama_id & ";connect error;" & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowDesc("customer_mama_no") = mMama.no
                        adoDataRowDesc("employee_num") = 1
                        adoDsDesc.Tables("desc_customer_mama_t").Rows.Add(adoDataRowDesc)
                        adoDaDesc.Update(adoDsDesc.Tables("desc_customer_mama_t"))
                        adoDsDesc.Tables("desc_customer_mama_t").AcceptChanges()
                    End If
                Else
                    For nm = 0 To nBabyCount - 1
                        Dim mCamera As New camera_t
                        Dim mRtsp As New room_rtsp_t
                        bFlag = GetCamera(adoConnection, adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("camera_no"), mCamera)
                        bFlag = GetRtsp(adoConnection, mCamera.ip_address, mRtsp)
                        mAPPBabyList.Add(New APPbabydatalisttModel() With {
                                        .name = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("name"),
                                        .gender = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("gender"),
                                        .birthday = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("birthday"),
                                        .title = "",
                                        .birthweight = "",
                                        .peeNum = "",
                                        .pooNum = "",
                                        .mamaFeed = "",
                                        .breastmilk = "",
                                        .formulamilk = "",
                                        .temperature = "",
                                        .weight = "",
                                        .jaundice = "",
                                        .babycamera = mRtsp.camws
                                        })
                    Next
                    '新增備註
                    sSql = "SELECT * FROM desc_customer_mama_t WHERE no = 0"
                    Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsDesc As New DataSet
                    Dim adoDataRowDesc As DataRow
                    Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                    adoDaDesc.Fill(adoDsDesc, "desc_customer_mama_t")
                    adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                    adoDataRowDesc = adoDsDesc.Tables("desc_customer_mama_t").NewRow
                    adoDataRowDesc("description") = sStartTime & ";" & room_no & ";" & mama_id & ";connect error;" & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowDesc("customer_mama_no") = mMama.no
                    adoDataRowDesc("employee_num") = 1
                    adoDsDesc.Tables("desc_customer_mama_t").Rows.Add(adoDataRowDesc)
                    adoDaDesc.Update(adoDsDesc.Tables("desc_customer_mama_t"))
                    adoDsDesc.Tables("desc_customer_mama_t").AcceptChanges()
                End If

                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mBabyCamera.returnstatus = 1
                mBabyCamera.returndescription = "成功"
                mBabyCamera.mama_name = mMama.name
                mBabyCamera.babydatalist = mAPPBabyList
                Call WriteLogFile(smLogFilePath, "[I_03_GetBabyCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyCamera))
                Return JsonConvert.SerializeObject(mBabyCamera)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mBabyCamera.returnstatus = 0
                mBabyCamera.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[I_03_GetBabyCamera]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyCamera))
                Return JsonConvert.SerializeObject(mBabyCamera)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[I_03_GetBabyCamera]" & "[Exception] :" & "room_no:" & room_no & ";" & "mama_id:" & mama_id & ";" & ex.Message)
            mBabyCamera.returnstatus = 0
            'mBabyCamera.returndescription = "寶寶APP-取得寶寶視訊資訊異常 :" & ex.Message
            mBabyCamera.returndescription = "寶寶APP-取得寶寶視訊資訊異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mBabyCamera)
        End Try
    End Function
    <WebMethod(Description:="加密字串解密")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function I_04_Decode(encode As String) As String
        Dim mReturn As New GetDeCodeModel
        Try
            Call WriteLogFile(smLogFilePath, "[I_04_Decode]" & "step1." & "[Input] :" & "encode:" & encode)
            If String.IsNullOrEmpty(encode) Then
                mReturn.decode = ""
                Call WriteLogFile(smLogFilePath, "[I_04_Decode]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                mReturn.decode = decode(encode)
                Call WriteLogFile(smLogFilePath, "[I_04_Decode]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[I_04_Decode]" & "[Exception] :" & "encode:" & encode & ";" & ex.Message)
            mReturn.decode = ""
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="寶寶視訊-驗證碼確認")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function I_05_Check(authCode As String, mama_id As String) As String
        Dim mReturn As New GetCheckCodeModel
        Dim sCustomerReturn As String = ""
        Dim sAuthCode As String = ""
        Dim sSql As String = ""
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step1." & "[Input] :" & "authCode:" & authCode & ";" & "mama_id:" & mama_id)
            If String.IsNullOrEmpty(authCode) Then
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 0
                mReturn.returndescription = "驗證碼錯誤，請輸入驗證碼"
                Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If


            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                mama_id = decode(mama_id)
                Dim mMamaChk As New customer_mama_t
                If String.IsNullOrEmpty(mama_id) Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號"
                    Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    If GetCustomerMamaByAPP(adoConnection, mama_id, mMamaChk) = False Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無入住者資料"
                        Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If
                'MARK
                'If smForeignMode <> "DEV" Then
                '    If GetMamaBabyData(smForeignUrl, mama_id, sCustomerReturn) = False Then '連接前端資料
                '        If smAreaNmae = "內湖" Then
                '            If mMamaChk.room_list_no < 44 Then
                '                mReturn.returnstatus = 0
                '                mReturn.returndescription = "前端產後系統連結異常"
                '                Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                '                Return JsonConvert.SerializeObject(mReturn)
                '            End If
                '        Else
                '            If mMamaChk.room_list_no < 41 Then
                '                mReturn.returnstatus = 0
                '                mReturn.returndescription = "前端產後系統連結異常"
                '                Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                '                Return JsonConvert.SerializeObject(mReturn)
                '            End If
                '        End If

                '    Else
                '        Dim objJosonChk As JObject
                '        objJosonChk = JsonConvert.DeserializeObject(Of JObject)(sCustomerReturn)
                '        If objJosonChk("msgCode").ToString <> "00" Then
                '            If smAreaNmae = "內湖" Then
                '                If mMamaChk.room_list_no < 44 Then
                '                    mReturn.returnstatus = 0
                '                    mReturn.returndescription = "前端產後系統查無媽媽資料"
                '                    Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                '                    Return JsonConvert.SerializeObject(mReturn)
                '                End If
                '            Else
                '                If mMamaChk.room_list_no < 41 Then
                '                    mReturn.returnstatus = 0
                '                    mReturn.returndescription = "前端產後系統查無媽媽資料"
                '                    Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                '                    Return JsonConvert.SerializeObject(mReturn)
                '                End If
                '            End If
                '        End If
                '    End If
                'Else
                '    'If mMamaChk.room_list_no < 44 Then
                '    '    mReturn.returnstatus = 0
                '    '    mReturn.returndescription = "查無前端產後系統媽媽資料"
                '    '    Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                '    '    Return JsonConvert.SerializeObject(mReturn)
                '    'End If
                'End If

                If smForeignMode <> "DEV" Then
                    If GetMamaBabyData(smForeignUrl, mama_id, sCustomerReturn) Then '連接前端資料
                        '進行JSON 字串解析
                        Dim objJoson As JObject
                        objJoson = JsonConvert.DeserializeObject(Of JObject)(sCustomerReturn)
                        sAuthCode = objJoson("authCode")
                        If objJoson("msgCode").ToString = "00" Then
                            '取得媽媽資料
                            Dim mMama As New customer_mama_t
                            If GetCustomerMamaByAPP(adoConnection, mama_id, mMama) Then
                                If authCode.Trim = sAuthCode.Trim Then
                                    Dim sUrl As String = ""
                                    sUrl = "http://" & smBabyDomain & "/APP/cctv?"
                                    Dim sRoomListno As Int32 = mMama.room_list_no
                                    Dim mRoom As New room_list_t
                                    Dim nbFlag As Boolean = GetRoom(adoConnection, sRoomListno, mRoom)
                                    Dim sMamaId As String = encode(mama_id.Trim)
                                    Dim sRoomno As String = encode(mRoom.room_no)
                                    sUrl = sUrl & "roomno=" & sRoomno & "&mama=" & sMamaId
                                    '取得寶寶資料
                                    adoConnection.Close()
                                    adoConnection.Dispose()
                                    adoConnection = Nothing
                                    mReturn.returnstatus = 1
                                    mReturn.returndescription = "成功"
                                    mReturn.app_babycamera_url = sUrl
                                    Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                    Return JsonConvert.SerializeObject(mReturn)
                                Else
                                    adoConnection.Close()
                                    adoConnection.Dispose()
                                    adoConnection = Nothing
                                    mReturn.returnstatus = 0
                                    mReturn.returndescription = "驗證碼錯誤，請輸入驗證碼"
                                    Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                    Return JsonConvert.SerializeObject(mReturn)
                                End If
                            Else
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                mReturn.returndescription = "驗證碼錯誤，請輸入驗證碼"
                                Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                        Else
                            Dim mMama As New customer_mama_t
                            If GetCustomerMamaByAPP(adoConnection, mama_id, mMama) Then
                                sAuthCode = mMama.authcode
                                If authCode.Trim = sAuthCode.Trim Then
                                    Dim sUrl As String = ""
                                    sUrl = "http://" & smBabyDomain & "/APP/cctv?"

                                    Dim sRoomListno As Int32 = mMama.room_list_no
                                    Dim mRoom As New room_list_t
                                    Dim nbFlag As Boolean = GetRoom(adoConnection, sRoomListno, mRoom)
                                    Dim sMamaId As String = encode(mama_id.Trim)
                                    Dim sRoomno As String = encode(mRoom.room_no)
                                    sUrl = sUrl & "roomno=" & sRoomno & "&mama=" & sMamaId
                                    '取得寶寶資料
                                    adoConnection.Close()
                                    adoConnection.Dispose()
                                    adoConnection = Nothing
                                    mReturn.returnstatus = 1
                                    mReturn.returndescription = "成功"
                                    mReturn.app_babycamera_url = sUrl
                                    Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                    Return JsonConvert.SerializeObject(mReturn)
                                Else
                                    adoConnection.Close()
                                    adoConnection.Dispose()
                                    adoConnection = Nothing
                                    mReturn.returnstatus = 0
                                    mReturn.returndescription = "驗證碼錯誤，請輸入驗證碼"
                                    Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                    Return JsonConvert.SerializeObject(mReturn)
                                End If
                            Else
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                mReturn.returndescription = "驗證碼錯誤，請輸入驗證碼"
                                Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                        End If
                    Else
                        '取得媽媽資料
                        Dim mMama As New customer_mama_t
                        If GetCustomerMamaByAPP(adoConnection, mama_id, mMama) Then
                            sAuthCode = mMama.authcode
                            If authCode.Trim = sAuthCode.Trim Then
                                Dim sUrl As String = ""
                                sUrl = "http://" & smBabyDomain & "/APP/cctv?"

                                Dim sRoomListno As Int32 = mMama.room_list_no
                                Dim mRoom As New room_list_t
                                Dim nbFlag As Boolean = GetRoom(adoConnection, sRoomListno, mRoom)
                                Dim sMamaId As String = encode(mama_id.Trim)
                                Dim sRoomno As String = encode(mRoom.room_no)
                                sUrl = sUrl & "roomno=" & sRoomno & "&mama=" & sMamaId
                                '取得寶寶資料
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 1
                                mReturn.returndescription = "成功"
                                mReturn.app_babycamera_url = sUrl
                                Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            Else
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                mReturn.returnstatus = 0
                                mReturn.returndescription = "驗證碼錯誤，請輸入驗證碼"
                                Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                                Return JsonConvert.SerializeObject(mReturn)
                            End If
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "驗證碼錯誤，請輸入驗證碼"
                            Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    End If
                Else
                    Dim mMama As New customer_mama_t
                    If GetCustomerMamaByAPP(adoConnection, mama_id, mMama) Then
                        sAuthCode = mMama.authcode
                        If authCode.Trim = sAuthCode.Trim Then
                            Dim sUrl As String = ""
                            sUrl = "http://" & smBabyDomain & "/APP/cctv?"

                            Dim sRoomListno As Int32 = mMama.room_list_no
                            Dim mRoom As New room_list_t
                            Dim nbFlag As Boolean = GetRoom(adoConnection, sRoomListno, mRoom)
                            Dim sMamaId As String = encode(mama_id.Trim)
                            Dim sRoomno As String = encode(mRoom.room_no)
                            sUrl = sUrl & "roomno=" & sRoomno & "&mama=" & sMamaId
                            '取得寶寶資料
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 1
                            mReturn.returndescription = "成功"
                            mReturn.app_babycamera_url = sUrl
                            Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "驗證碼錯誤，請輸入驗證碼"
                            Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "驗證碼錯誤，請輸入驗證碼"
                        Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If

                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 0
                mReturn.returndescription = "驗證碼錯誤，請輸入驗證碼"
                Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[I_05_Check]" & "[Exception] :" & "authCode:" & authCode & ";" & "mama_id:" & mama_id & ";" & ex.Message)
            mReturn.returnstatus = 0
            mReturn.returndescription = "寶寶視訊-驗證碼確認異常 :" & ex.Message
            mReturn.returndescription = "寶寶視訊-驗證碼確認異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="寶寶視訊-媽媽ID確認")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function I_06_CheckMamaId(mama_id As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim sCustomerReturn As String = ""
        Dim sAuthCode As String = ""
        Dim sSql As String = ""
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[I_06_CheckMamaId]" & "step1." & "[Input] :" & "mama_id:" & mama_id)
            If String.IsNullOrEmpty(mama_id) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "入住者身分證號錯誤，請輸入入住者身分證號"
                Call WriteLogFile(smLogFilePath, "[I_06_CheckMamaId]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    mama_id = decode(mama_id)
                    Dim mMamaChk As New customer_mama_t
                    If GetCustomerMamaByAPP(adoConnection, mama_id, mMamaChk) = False Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無入住者資料"
                        Call WriteLogFile(smLogFilePath, "[I_06_CheckMamaId]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "成功"
                        Call WriteLogFile(smLogFilePath, "[I_06_CheckMamaId]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[I_06_CheckMamaId]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[I_06_CheckMamaId]" & "[Exception] :" & "mama_id:" & mama_id & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "寶寶視訊-媽媽ID確認異常 :" & ex.Message
            mReturn.returndescription = "寶寶視訊-媽媽ID確認異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="刪除寶寶資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function I_07_DelRoomBaby(room_no As String, mama_id As String, camera_name As String, employee_number As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[I_07_DelRoomBaby]" & "step1." & "[Input] :" & "room_no:" & room_no & ";" & "mama_id:" & mama_id & ";" & "camera_name:" & camera_name & ";" & "employee_number:" & employee_number)
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '判斷輸入欄位
                '取得鏡頭資料
                Dim mCamera As New camera_t
                If GetCamera(adoConnection, "", camera_name.Trim, mCamera) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無寶寶資料"
                    Call WriteLogFile(smLogFilePath, "[I_07_DelRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得房間編號
                Dim mReoom As New room_list_t
                If GetRoom(adoConnection, room_no, mReoom) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無入住資料"
                    Call WriteLogFile(smLogFilePath, "[I_07_DelRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得媽媽編號
                Dim mCustomer As New customer_mama_t
                If GetCustomerMamaByIdRoom(adoConnection, mama_id, mReoom.no, mCustomer) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無入住者資料"
                    Call WriteLogFile(smLogFilePath, "[I_07_DelRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得員工編號
                Dim mEmp As New employee_t
                If GetEmployeeData(adoConnection, employee_number, "", mEmp) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號"
                    Call WriteLogFile(smLogFilePath, "[I_07_DelRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                'DelRoomBaby
                Dim sDelSql As String = "DELETE FROM customer_baby_t WHERE customer_mama_no=" & mCustomer.no & " AND camera_no=" & mCamera.no
                Dim adoTraDelCommand As New MySqlConnector.MySqlCommand
                adoTraDelCommand.Connection = adoConnection
                adoTraDelCommand.CommandTimeout = 0
                adoTraDelCommand.CommandText = sDelSql
                adoTraDelCommand.ExecuteNonQuery()

                '新增備註資料
                Dim sSql As String = ""
                sSql = "SELECT * FROM desc_customer_mama_t WHERE no = 0"
                Dim adoDaDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsDesc As New DataSet
                Dim adoDataRowDesc As DataRow
                Dim adoCbDesc As New MySqlConnector.MySqlCommandBuilder(adoDaDesc)
                adoDaDesc.Fill(adoDsDesc, "desc_customer_mama_t")
                adoDaDesc.InsertCommand = adoCbDesc.GetInsertCommand()
                adoDataRowDesc = adoDsDesc.Tables("desc_customer_mama_t").NewRow
                adoDataRowDesc("description") = "刪除" & room_no & "房寶寶資料" & mama_id & camera_name
                adoDataRowDesc("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                adoDataRowDesc("customer_mama_no") = mCustomer.no
                adoDataRowDesc("employee_num") = mEmp.no
                adoDsDesc.Tables("desc_customer_mama_t").Rows.Add(adoDataRowDesc)
                adoDaDesc.Update(adoDsDesc.Tables("desc_customer_mama_t"))
                adoDsDesc.Tables("desc_customer_mama_t").AcceptChanges()
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 1
                mReturn.returndescription = "成功"
                Call WriteLogFile(smLogFilePath, "[I_07_DelRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 0
                mReturn.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[I_07_DelRoomBaby]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[I_07_DelRoomBaby]" & "[Exception] :" & "room_no:" & room_no & ";" & "mama_id:" & mama_id & ";" & "camera_name:" & camera_name & ";" & "employee_number:" & employee_number & ";" & ex.Message)
            mReturn.returnstatus = 0
            mReturn.returndescription = "刪除寶寶資料異常 :" & ex.Message
            mReturn.returndescription = "刪除寶寶資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得讀卡機下拉選單")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function I_08_GetAccList() As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mAccList As New GetAccListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[I_08_GetAccList]" & "step1." & "[Input] :" & "NULL")
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                sSql = "SELECT * FROM access_ctl_list_t  ORDER BY default_setting_no,card_reader_num"
                Dim adoAcc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoAccDataSet As New DataSet
                Dim nAccCount As Int32
                adoAcc.Fill(adoAccDataSet, "access_ctl_list_t")
                nAccCount = adoAccDataSet.Tables("access_ctl_list_t").Rows.Count
                Dim mAcclst As New List(Of AccListModel)
                For ni = 0 To nAccCount - 1
                    mAcclst.Add(New AccListModel() With {
                                   .no = adoAccDataSet.Tables("access_ctl_list_t").Rows(ni)("no"),
                                   .name = adoAccDataSet.Tables("access_ctl_list_t").Rows(ni)("name"),
                                   .ipaddress = adoAccDataSet.Tables("access_ctl_list_t").Rows(ni)("ip_address")
                                   })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mAccList.returnstatus = 1
                mAccList.returndescription = "成功"
                mAccList.acclist = mAcclst
                Call WriteLogFile(smLogFilePath, "[I_08_GetAccList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccList))
                Return JsonConvert.SerializeObject(mAccList)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mAccList.returnstatus = 0
                mAccList.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[I_08_GetAccList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mAccList))
                Return JsonConvert.SerializeObject(mAccList)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[I_08_GetAccList]" & "[Exception] :" & "NULL" & ";" & ex.Message)
            mAccList.returnstatus = 0
            'mAccList.returndescription = "取得讀卡機下拉選單異常 :" & ex.Message
            mAccList.returndescription = "取得讀卡機下拉選單異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mAccList)
        End Try

    End Function
    <WebMethod(Description:="POP_Message取得緊急求救告警資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function I_09_GetPbxUrgent() As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mUrgentList As New GetPbxUrgentListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[I_09_GetPbxUrgent]" & "step1." & "[Input] :" & "NULL")
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                sSql = "SELECT ext_num FROM pbx_urgent_t WHERE alarm_status=1  GROUP BY ext_num "
                Dim adoUrgent As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoUrgentDataSet As New DataSet
                Dim nUrgentCount As Int32
                adoUrgent.Fill(adoUrgentDataSet, "pbx_urgent_t")
                nUrgentCount = adoUrgentDataSet.Tables("pbx_urgent_t").Rows.Count
                Dim mPbxUrgentlst As New List(Of PbxUrgentListModel)
                For ni = 0 To nUrgentCount - 1
                    '取得分機號碼位置中文
                    Dim mPbxMap As New pbx_map_t
                    Dim sPbxAlert As String = ""
                    If GetPbxMap(adoConnection, adoUrgentDataSet.Tables("pbx_urgent_t").Rows(ni)("ext_num"), mPbxMap) Then
                        sPbxAlert = mPbxMap.explanation & " "
                    Else
                        sPbxAlert = "分機:" & adoUrgentDataSet.Tables("pbx_urgent_t").Rows(ni)("ext_num") & " 緊急求救"
                    End If
                    mPbxUrgentlst.Add(New PbxUrgentListModel() With {
                                   .ext_num = adoUrgentDataSet.Tables("pbx_urgent_t").Rows(ni)("ext_num"),
                                   .alertmsg = sPbxAlert
                                   })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mUrgentList.returnstatus = 1
                mUrgentList.returndescription = "成功"
                mUrgentList.pbxurgentlist = mPbxUrgentlst
                Call WriteLogFile(smLogFilePath, "[I_09_GetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mUrgentList))
                Return JsonConvert.SerializeObject(mUrgentList)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mUrgentList.returnstatus = 0
                mUrgentList.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[I_09_GetPbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mUrgentList))
                Return JsonConvert.SerializeObject(mUrgentList)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[I_09_GetPbxUrgent]" & "[Exception] :" & "NULL" & ";" & ex.Message)
            mUrgentList.returnstatus = 0
            'mUrgentList.returndescription = "POP_Message取得緊急求救告警資料異常 :" & ex.Message
            mUrgentList.returndescription = "POP_Message取得緊急求救告警資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mUrgentList)
        End Try

    End Function
    <WebMethod(Description:="POPMessage_關閉緊急求救告警資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function I_10_ClosePbxUrgent(ext_num As String, employee_number As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[I_10_ClosePbxUrgent]" & "step1." & "[Input] :" & "ext_num:" & ext_num & ";" & "employee_number:" & employee_number)
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '判斷輸入欄位
                Dim mPbxMap As New pbx_map_t
                Dim sPbxAlert As String = ""
                If GetPbxMap(adoConnection, ext_num, mPbxMap) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無設定資料"
                    Call WriteLogFile(smLogFilePath, "[I_10_ClosePbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得員工編號
                Dim mEmp As New employee_t
                If GetEmployeeData(adoConnection, employee_number, "", mEmp) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號"
                    Call WriteLogFile(smLogFilePath, "[I_10_ClosePbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                Dim sSql As String = ""
                sSql = "SELECT * FROM pbx_urgent_t WHERE ext_num='" & ext_num.Trim & "' AND closed_t='1911-01-01 00:00:00' AND event_status=1 AND alarm_status=1 "
                Dim adoDaAccPbx As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsAccPbx As New DataSet
                Dim adoDataRowAccPbx As DataRow
                Dim dTemp As DateTime = DateTime.Now
                Dim adoCbAccPbx As New MySqlConnector.MySqlCommandBuilder(adoDaAccPbx)
                adoDaAccPbx.Fill(adoDsAccPbx, "pbx_urgent_t")
                Dim nPbxCnt As Long = adoDsAccPbx.Tables("pbx_urgent_t").Rows.Count
                For nj = 0 To nPbxCnt - 1
                    adoDaAccPbx.UpdateCommand = adoCbAccPbx.GetUpdateCommand()
                    adoDataRowAccPbx = adoDsAccPbx.Tables("pbx_urgent_t").Rows(nj)
                    'adoDataRowAccPbx("event_status") = 0
                    adoDataRowAccPbx("alarm_status") = 0
                    'adoDataRowAccPbx("closed_t") = dTemp.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDaAccPbx.Update(adoDsAccPbx.Tables("pbx_urgent_t"))
                    adoDsAccPbx.Tables("pbx_urgent_t").AcceptChanges()
                    '新增APP緊急求救備註
                    sSql = "SELECT * FROM desc_pbx_urgent_t WHERE no = 0"
                    Dim adoDapbxDesc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDspbxDesc As New DataSet
                    Dim adoDataRowpbxDesc As DataRow
                    Dim adoCbpbxDesc As New MySqlConnector.MySqlCommandBuilder(adoDapbxDesc)
                    adoDapbxDesc.Fill(adoDspbxDesc, "desc_pbx_urgent_t")
                    adoDapbxDesc.InsertCommand = adoCbpbxDesc.GetInsertCommand()
                    adoDataRowpbxDesc = adoDspbxDesc.Tables("desc_pbx_urgent_t").NewRow
                    adoDataRowpbxDesc("description") = "緊急求救訊息 OFF;" & "分機:" & adoDataRowAccPbx("ext_num")
                    adoDataRowpbxDesc("created_t") = dTemp.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowpbxDesc("employee_num") = mEmp.no
                    adoDataRowpbxDesc("pbx_urgent_no") = adoDataRowAccPbx("no")
                    adoDspbxDesc.Tables("desc_pbx_urgent_t").Rows.Add(adoDataRowpbxDesc)
                    adoDapbxDesc.Update(adoDspbxDesc.Tables("desc_pbx_urgent_t"))
                    adoDspbxDesc.Tables("desc_pbx_urgent_t").AcceptChanges()
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 1
                mReturn.returndescription = "成功"
                Call WriteLogFile(smLogFilePath, "[I_10_ClosePbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 0
                mReturn.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[I_10_ClosePbxUrgent]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[I_10_ClosePbxUrgent]" & "[Exception] :" & "ext_num:" & ext_num & ";" & "employee_number:" & employee_number & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "POPMessage_關閉緊急求救告警資料異常 :" & ex.Message
            mReturn.returndescription = "POPMessage_關閉緊急求救告警資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="公區批次開卡")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function J_01_SetAccBatch() As String
        '變數宣告
        Dim sSql As String = "" 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mReaderOpen As New SetReaderOpenModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[J_01_SetAccBatch]" & "step1." & "[Input] :" & "NULL")
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                Dim nCnt As Int16 = 2000
                sSql = " SELECT access_card_no FROM postpartumcenter.access_ctl_punch_in_record_t where created_t >='2021-10-28 18:00:00' and work_flag='2' group by access_card_no"
                Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDataSet As New DataSet
                adoAdapter.Fill(adoDataSet, "TmpCode")
                Dim nIpCnt As Int32 = adoDataSet.Tables("TmpCode").Rows.Count
                For nj = 0 To adoDataSet.Tables("TmpCode").Rows.Count - 1
                    nCnt = 2000 + nj
                    Dim saccess_card_no = adoDataSet.Tables("TmpCode").Rows(nj)("access_card_no")
                    sSql = "SELECT * FROM access_ctl_list_t WHERE 0=0 AND type=0 AND status=1  "
                    Dim adoDaReader As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsReader As New DataSet
                    Dim adoCbReader As New MySqlConnector.MySqlCommandBuilder(adoDaReader)
                    adoDaReader.Fill(adoDsReader, "access_ctl_list_t")
                    Dim nReaderCnt As Int32 = adoDsReader.Tables("access_ctl_list_t").Rows.Count
                    Dim mReaderlist As New List(Of OpenstatuslistModel)
                    For ni = 0 To nReaderCnt - 1
                        Call wsWeakControl.E05_SetAccessControlMachineCardContent(adoDsReader.Tables("access_ctl_list_t").Rows(ni)("ip_address"), 1621, nCnt.ToString, Mid(saccess_card_no.Trim, 1, 5), Mid(saccess_card_no.Trim, 7, 5), "0", "0")
                    Next
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderOpen.returnstatus = 1
                mReaderOpen.returndescription = "成功"
                Call WriteLogFile(smLogFilePath, "[J_01_SetAccBatch]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderOpen.returnstatus = 0
                mReaderOpen.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[J_01_SetAccBatch]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[J_01_SetAccBatch]" & "[Exception] :" & "NULL" & ";" & ex.Message)
            mReaderOpen.returnstatus = 0
            'mReaderOpen.returndescription = "公區批次開卡異常 :" & ex.Message
            mReaderOpen.returndescription = "公區批次開卡異常 : 請聯絡維護工程師" & ex.Message
            Return JsonConvert.SerializeObject(mReaderOpen)
        End Try
    End Function
    <WebMethod(Description:="寶寶撥放器-取得寶寶視訊資訊")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function J_02_GetRoomBabyCamera(room_no As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mBabyCamera As New GetAPPBabyCameraModel
        Dim sCustomerReturn As String = ""
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step1." & "[Input] :" & "room_no:" & room_no)
            If String.IsNullOrEmpty(room_no) Then
                mBabyCamera.returnstatus = 0
                mBabyCamera.returndescription = "查詢條件錯誤，請輸入查詢條件"
                adoConnection.Close()
                adoConnection = Nothing
                Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step3." & "[Return String] :" & JsonConvert.SerializeObject(mBabyCamera))
                Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step4." & ";" & "[CloseDb] :" & "adoConnection")
                Return JsonConvert.SerializeObject(mBabyCamera)
            Else
                '開啟資料庫連結
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    '房號資料
                    sSql = "SELECT * FROM room_list_t WHERE room_no='" & room_no & "'"
                    Dim adoRoomSetAdapter As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoRoomSetDataSet As New DataSet
                    Dim RoomSetno As Int32 = 0
                    adoRoomSetAdapter.Fill(adoRoomSetDataSet, "room_list_t")
                    If adoRoomSetDataSet.Tables("room_list_t").Rows.Count > 0 Then
                        RoomSetno = adoRoomSetDataSet.Tables("room_list_t").Rows(0)("no")
                        adoRoomSetDataSet.Dispose()
                        adoRoomSetAdapter.Dispose()
                        adoRoomSetDataSet = Nothing
                        adoRoomSetAdapter = Nothing
                        '取得媽媽資料
                        sSql = "SELECT * FROM customer_mama_t WHERE room_list_no=" & RoomSetno & " AND check_in_t <= '" & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") & "' AND check_out_t>='" & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") & "' ORDER BY check_in_t DESC "
                        Dim adoMamaSetAdapter As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoMamaSetDataSet As New DataSet
                        Dim MamaSetno As Int32 = 0
                        Dim MamaSetname As String = ""
                        adoMamaSetAdapter.Fill(adoMamaSetDataSet, "customer_mama_t")
                        If adoMamaSetDataSet.Tables("customer_mama_t").Rows.Count > 0 Then
                            MamaSetno = adoMamaSetDataSet.Tables("customer_mama_t").Rows(0)("no")
                            MamaSetname = adoMamaSetDataSet.Tables("customer_mama_t").Rows(0)("name")
                            adoMamaSetDataSet.Dispose()
                            adoMamaSetAdapter.Dispose()
                            adoMamaSetDataSet = Nothing
                            adoMamaSetAdapter = Nothing
                            Dim Babycamer(3) As String
                            For nj = 0 To 3
                                Babycamer(nj) = ""
                            Next
                            '取得寶寶視訊串流
                            sSql = "SELECT * FROM customer_baby_t WHERE customer_mama_no=" & MamaSetno
                            Dim adoBaby As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                            Dim adoBabyDataSet As New DataSet
                            Dim nBabyCount As Int32
                            adoBaby.Fill(adoBabyDataSet, "customer_baby_t")
                            nBabyCount = adoBabyDataSet.Tables("customer_baby_t").Rows.Count
                            '取得前端寶寶資料
                            Dim mAPPBabyList As New List(Of APPbabydatalisttModel)
                            For nm = 0 To nBabyCount - 1
                                Dim mCamera As New camera_t
                                Dim mRtsp As New room_rtsp_t
                                '取得寶寶鏡頭資料
                                sSql = "SELECT * FROM camera_t WHERE no=" & adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("camera_no")
                                Dim adoCameraAdapter As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoCameraDataSet As New DataSet
                                Dim sIP As String = ""
                                Dim Rtspno As Int32 = 0
                                adoCameraAdapter.Fill(adoCameraDataSet, "camera_t")
                                If adoCameraDataSet.Tables("camera_t").Rows.Count > 0 Then
                                    sIP = adoCameraDataSet.Tables("camera_t").Rows(0)("ip_address")
                                    adoCameraDataSet.Dispose()
                                    adoCameraAdapter.Dispose()
                                    adoCameraDataSet = Nothing
                                    adoCameraAdapter = Nothing
                                    '取得寶寶鏡頭RTSP資料
                                    sSql = "SELECT * FROM room_rtsp_t WHERE camip='" & sIP & "'"
                                    Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                    Dim adoDataSet As New DataSet
                                    adoAdapter.Fill(adoDataSet, "TmpCode")
                                    If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                                        Rtspno = adoDataSet.Tables("TmpCode").Rows(0)("no")
                                        adoDataSet.Dispose()
                                        adoAdapter.Dispose()
                                        adoDataSet = Nothing
                                        adoAdapter = Nothing
                                    Else
                                        adoDataSet.Dispose()
                                        adoAdapter.Dispose()
                                        adoDataSet = Nothing
                                        adoAdapter = Nothing
                                        adoConnection.Close()
                                        adoConnection = Nothing
                                        mBabyCamera.returnstatus = 0
                                        mBabyCamera.returndescription = "查無寶寶鏡頭Rtsp"
                                        Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step3." & "[Return String] :" & JsonConvert.SerializeObject(mBabyCamera))
                                        Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step4." & ";" & "[CloseDb] :" & "adoConnection")
                                        Return JsonConvert.SerializeObject(mBabyCamera)
                                    End If
                                Else
                                    adoCameraDataSet.Dispose()
                                    adoCameraAdapter.Dispose()
                                    adoCameraDataSet = Nothing
                                    adoCameraAdapter = Nothing
                                    adoConnection.Close()
                                    adoConnection = Nothing
                                    mBabyCamera.returnstatus = 0
                                    mBabyCamera.returndescription = "查無寶寶鏡頭IP"
                                    Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step3." & "[Return String] :" & JsonConvert.SerializeObject(mBabyCamera))
                                    Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step4." & ";" & "[CloseDb] :" & "adoConnection")
                                    Return JsonConvert.SerializeObject(mBabyCamera)
                                End If
                                If smAreaNmae = "內湖" Then
                                    mAPPBabyList.Add(New APPbabydatalisttModel() With {
                                       .name = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("name"),
                                       .gender = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("gender"),
                                       .birthday = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("birthday"),
                                       .title = "",
                                       .birthweight = "",
                                       .peeNum = "",
                                       .pooNum = "",
                                       .mamaFeed = "",
                                       .breastmilk = "",
                                       .formulamilk = "",
                                       .temperature = "",
                                       .weight = "",
                                       .jaundice = "",
                                       .babycamera = "ws://10.20.32.207:50" & Format(Rtspno, "00") & "/"
                                       })
                                ElseIf smAreaNmae = "新竹" Then
                                    mAPPBabyList.Add(New APPbabydatalisttModel() With {
                                       .name = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("name"),
                                       .gender = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("gender"),
                                       .birthday = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("birthday"),
                                       .title = "",
                                       .birthweight = "",
                                       .peeNum = "",
                                       .pooNum = "",
                                       .mamaFeed = "",
                                       .breastmilk = "",
                                       .formulamilk = "",
                                       .temperature = "",
                                       .weight = "",
                                       .jaundice = "",
                                       .babycamera = "ws://10.20.76.33:50" & Format(Rtspno, "00") & "/"
                                       })
                                Else
                                    mAPPBabyList.Add(New APPbabydatalisttModel() With {
                                        .name = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("name"),
                                        .gender = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("gender"),
                                        .birthday = adoBabyDataSet.Tables("customer_baby_t").Rows(nm)("birthday"),
                                        .title = "",
                                        .birthweight = "",
                                        .peeNum = "",
                                        .pooNum = "",
                                        .mamaFeed = "",
                                        .breastmilk = "",
                                        .formulamilk = "",
                                        .temperature = "",
                                        .weight = "",
                                        .jaundice = "",
                                        .babycamera = "ws://10.20.76.33:50" & Format(Rtspno, "00") & "/"
                                        })
                                End If

                            Next
                            mBabyCamera.returnstatus = 1
                            mBabyCamera.returndescription = "成功"
                            mBabyCamera.mama_name = MamaSetname
                            mBabyCamera.babydatalist = mAPPBabyList
                            adoBaby.Dispose()
                            adoBabyDataSet.Dispose()
                            adoBaby = Nothing
                            adoBabyDataSet = Nothing
                            Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step2." & "[Set Nothing] :" & "adoBaby" & ";" & "adoBabyDataSet")
                            Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step3." & "[Return String] :" & JsonConvert.SerializeObject(mBabyCamera))
                            adoConnection.Close()
                            adoConnection = Nothing
                            Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step4." & ";" & "[CloseDb] :" & "adoConnection")
                            Return JsonConvert.SerializeObject(mBabyCamera)
                        Else
                            adoMamaSetDataSet.Dispose()
                            adoMamaSetAdapter.Dispose()
                            adoMamaSetDataSet = Nothing
                            adoMamaSetAdapter = Nothing
                            adoConnection.Close()
                            adoConnection = Nothing
                            mBabyCamera.returnstatus = 0
                            mBabyCamera.returndescription = "查無媽媽資料"
                            Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step3." & "[Return String] :" & JsonConvert.SerializeObject(mBabyCamera))
                            Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step4." & ";" & "[CloseDb] :" & "adoConnection")
                            Return JsonConvert.SerializeObject(mBabyCamera)
                        End If
                    Else
                        adoRoomSetDataSet.Dispose()
                        adoRoomSetAdapter.Dispose()
                        adoRoomSetDataSet = Nothing
                        adoRoomSetAdapter = Nothing
                        adoConnection.Close()
                        adoConnection = Nothing
                        mBabyCamera.returnstatus = 0
                        mBabyCamera.returndescription = "查無房號資料"
                        Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step3." & "[Return String] :" & JsonConvert.SerializeObject(mBabyCamera))
                        Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step4." & ";" & "[CloseDb] :" & "adoConnection")
                        Return JsonConvert.SerializeObject(mBabyCamera)
                    End If
                Else
                    adoConnection.Close()
                    adoConnection = Nothing
                    mBabyCamera.returnstatus = 0
                    mBabyCamera.returndescription = "開啟資料庫失敗"
                    Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step3." & "[Return String] :" & JsonConvert.SerializeObject(mBabyCamera))
                    Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "step4." & ";" & "[CloseDb] :" & "adoConnection")
                    Return JsonConvert.SerializeObject(mBabyCamera)
                End If
            End If

        Catch ex As Exception
            adoConnection.Close()
            adoConnection = Nothing
            Call WriteLogFile(smLogFilePath, "[J_02_GetRoomBabyCamera]" & "[Exception] :" & "room_no:" & room_no & ";" & ex.Message)
            mBabyCamera.returnstatus = 0
            'mBabyCamera.returndescription = "播放器-取得寶寶視訊資訊異常" & ex.Message
            mBabyCamera.returndescription = "播放器-取得寶寶視訊資訊異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mBabyCamera)
        End Try
    End Function
    <WebMethod(Description:="讀卡機全區開關門 0:開門 1:關門 2:開關門")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function J_03_SetALLOpen(ByVal nFlag As Int32) As String
        '變數宣告
        Dim sSql As String = "" 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mReaderOpen As New SetReaderOpenModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[J_03_SetALLOpen]" & "step1." & "[Input] :" & "NULL")
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                sSql = "SELECT * FROM access_ctl_list_t WHERE 0=0 AND type=0 AND status=1  " & sSqlWhere
                Dim adoDaReader As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsReader As New DataSet
                Dim adoCbReader As New MySqlConnector.MySqlCommandBuilder(adoDaReader)
                adoDaReader.Fill(adoDsReader, "access_ctl_list_t")
                Dim nReaderCnt As Int32 = adoDsReader.Tables("access_ctl_list_t").Rows.Count
                Dim mReaderlist As New List(Of OpenstatuslistModel)
                For ni = 0 To nReaderCnt - 1
                    Select Case nFlag
                        Case 0
                            '遠端開門
                            Call wsWeakControl.E12_SetOpen(adoDsReader.Tables("access_ctl_list_t").Rows(ni)("ip_address"), 1621)
                        Case 1
                            '遠端關門
                            Call wsWeakControl.E10_SetDoorClose(adoDsReader.Tables("access_ctl_list_t").Rows(ni)("ip_address"), 1621)
                        Case Else
                            '遠端開關門
                            Call wsWeakControl.E09_SetDoorOpen(adoDsReader.Tables("access_ctl_list_t").Rows(ni)("ip_address"), 1621)
                    End Select
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderOpen.returnstatus = 1
                mReaderOpen.returndescription = "成功"
                mReaderOpen.openstatuslist = mReaderlist
                Call WriteLogFile(smLogFilePath, "[J_03_SetALLOpen]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderOpen.returnstatus = 0
                mReaderOpen.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[J_03_SetALLOpen]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[J_03_SetALLOpen]" & "[Exception] :" & "NULL" & ";" & ex.Message)
            mReaderOpen.returnstatus = 0
            'mReaderOpen.returndescription = "讀卡機全部解鎖異常 :" & ex.Message
            mReaderOpen.returndescription = "讀卡機全部解鎖異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReaderOpen)
        End Try
    End Function
    <WebMethod(Description:="刪除所有讀卡機卡片資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function J_04_DelALLCard() As String
        '變數宣告
        Dim sSql As String = "" 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mReaderOpen As New SetReaderOpenModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[J_04_DelALLCard]" & "step1." & "[Input] :" & "NULL")
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                sSql = "SELECT * FROM access_ctl_list_t WHERE 0=0 AND status=1  " & sSqlWhere
                Dim adoDaReader As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsReader As New DataSet
                Dim adoCbReader As New MySqlConnector.MySqlCommandBuilder(adoDaReader)
                adoDaReader.Fill(adoDsReader, "access_ctl_list_t")
                Dim nReaderCnt As Int32 = adoDsReader.Tables("access_ctl_list_t").Rows.Count
                Dim mReaderlist As New List(Of OpenstatuslistModel)
                Dim bFlag As Boolean
                For ni = 0 To nReaderCnt - 1
                    If adoDsReader.Tables("access_ctl_list_t").Rows(ni)("type") = 0 Then
                        For nj = 499 To 499
                            If nj <> 1999 Then
                                '刪除門禁機卡片資料
                                bFlag = wsWeakControl.E05_SetAccessControlMachineCardContent(adoDsReader.Tables("access_ctl_list_t").Rows(ni)("ip_address"), 1621, nj.ToString, "00000", "00000", "0", "0").bReturnFlag
                            End If
                        Next
                    End If
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderOpen.returnstatus = 1
                mReaderOpen.returndescription = "成功"
                mReaderOpen.openstatuslist = mReaderlist
                Call WriteLogFile(smLogFilePath, "[J_04_DelALLCard]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderOpen.returnstatus = 0
                mReaderOpen.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[J_04_DelALLCard]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[J_04_DelALLCard]" & "[Exception] :" & "NULL" & ";" & ex.Message)
            mReaderOpen.returnstatus = 0
            'mReaderOpen.returndescription = "刪除所有讀卡機卡片資料異常 :" & ex.Message
            mReaderOpen.returndescription = "刪除所有讀卡機卡片資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReaderOpen)
        End Try
    End Function
    <WebMethod(Description:="讀卡機設定密碼")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function J_05_SetAllPaswd(sPassword As String) As String
        '變數宣告
        Dim sSql As String = "" 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mReaderOpen As New SetReaderOpenModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[J_05_SetAllPaswd]" & "step1." & "[Input] :" & "sPassword:" & sPassword)
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                sSql = "SELECT * FROM access_ctl_list_t WHERE 0=0 AND type=0 AND status=1  " & sSqlWhere
                Dim adoDaReader As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsReader As New DataSet
                Dim adoCbReader As New MySqlConnector.MySqlCommandBuilder(adoDaReader)
                adoDaReader.Fill(adoDsReader, "access_ctl_list_t")
                Dim nReaderCnt As Int32 = adoDsReader.Tables("access_ctl_list_t").Rows.Count
                Dim mReaderlist As New List(Of OpenstatuslistModel)
                For ni = 0 To nReaderCnt - 1
                    '設定密碼
                    Call wsWeakControl.E05_SetAccessControlMachineCardContent(adoDsReader.Tables("access_ctl_list_t").Rows(ni)("ip_address"), 1621, "1999", "00000", "00000", sPassword, "0")
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderOpen.returnstatus = 1
                mReaderOpen.returndescription = "成功"
                mReaderOpen.openstatuslist = mReaderlist
                Call WriteLogFile(smLogFilePath, "[J_05_SetAllPaswd]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderOpen.returnstatus = 0
                mReaderOpen.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[J_05_SetAllPaswd]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[J_05_SetAllPaswd]" & "[Exception] :" & "sPassword:" & sPassword & ";" & ex.Message)
            mReaderOpen.returnstatus = 0
            'mReaderOpen.returndescription = "讀卡機設定密碼異常 :" & ex.Message
            mReaderOpen.returndescription = "讀卡機設定密碼異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReaderOpen)
        End Try
    End Function
    <WebMethod(Description:="設定全部房間燈號")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function J_06_SetALLlight(ByVal nR As Int32, ByVal nG As Int32, ByVal nB As Int32) As String
        '變數宣告
        Dim sSql As String = "" 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mReaderOpen As New SetReaderOpenModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[J_06_SetALLlight]" & "step1." & "[Input] :" & "nR:" & nR & ";" & "nG:" & nG & ";" & "nB:" & nB)
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                sSql = "SELECT ip_address FROM room_light_setting_t GROUP BY ip_address"
                Dim adoDaReader As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsReader As New DataSet
                Dim adoCbReader As New MySqlConnector.MySqlCommandBuilder(adoDaReader)
                adoDaReader.Fill(adoDsReader, "room_light_setting_t")
                Dim nReaderCnt As Int32 = adoDsReader.Tables("room_light_setting_t").Rows.Count
                Dim mReaderlist As New List(Of OpenstatuslistModel)
                For ni = 0 To nReaderCnt - 1
                    Call wsWeakControl.A01_SetDoorlight(adoDsReader.Tables("room_light_setting_t").Rows(ni)("ip_address"), nR, nG, nB, 50)
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderOpen.returnstatus = 1
                mReaderOpen.returndescription = "成功"
                mReaderOpen.openstatuslist = mReaderlist
                Call WriteLogFile(smLogFilePath, "[J_06_SetALLlight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderOpen.returnstatus = 0
                mReaderOpen.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[J_06_SetALLlight]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[J_06_SetALLlight]" & "[Exception] :" & "nR:" & nR & ";" & "nG:" & nG & ";" & "nB:" & nB & ";" & ex.Message)
            mReaderOpen.returnstatus = 0
            mReaderOpen.returndescription = "設定全部房間燈號異常 :" & ex.Message
            mReaderOpen.returndescription = "設定全部房間燈號異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReaderOpen)
        End Try

    End Function
    <WebMethod(Description:="全部密碼加密")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function J_07_SetALLPassWord() As String
        '變數宣告
        Dim sSql As String = "" 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[J_07_SetALLPassWord]" & "step1." & "[Input] : NULL")
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '變更密碼
                sSql = "SELECT * FROM employee_t "
                Dim adoDaReader As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsReader As New DataSet
                Dim adoDataRowEmp As DataRow
                Dim adoCbReader As New MySqlConnector.MySqlCommandBuilder(adoDaReader)
                adoDaReader.Fill(adoDsReader, "employee_t")
                Dim nReaderCnt As Int32 = adoDsReader.Tables("employee_t").Rows.Count
                adoDaReader.UpdateCommand = adoCbReader.GetUpdateCommand
                For ni = 0 To nReaderCnt - 1
                    adoDataRowEmp = adoDsReader.Tables("employee_t").Rows(ni)
                    adoDataRowEmp("password") = encode(adoDataRowEmp("password"))
                Next
                adoDaReader.Update(adoDsReader.Tables("employee_t"))
                adoDsReader.Tables("employee_t").AcceptChanges()
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing

                Call WriteLogFile(smLogFilePath, "[J_07_SetALLPassWord]" & "step2." & "[Output] : OK")
                Return "OK"
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing

                Call WriteLogFile(smLogFilePath, "[J_07_SetALLPassWord]" & "step2." & "[Output] : 資料庫開啟失敗")
                Return "資料庫開啟失敗"
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[J_07_SetALLPassWord]" & "[Exception] :" & ex.Message)
            'Return "全部密碼加密異常 :" & ex.Message
            Return "全部密碼加密異常 : 請聯絡維護工程師"
        End Try

    End Function
    <WebMethod(Description:="查詢素材")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function K_01_MaterialList(materialtype As Int32, titlename As String, filename As String, no As Int32) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetMaterial As New GetMaterialModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[K_01_MaterialList]" & "step1." & "[Input] :" & "materialtype:" & materialtype & ";" & "titlename:" & titlename & ";" & "filename:" & filename)
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                If materialtype = 0 Or materialtype = 1 Then
                    sSqlWhere = sSqlWhere & " AND material_type=" & materialtype
                ElseIf materialtype = 2 Then
                    sSqlWhere = sSqlWhere & ""
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mGetMaterial.returnstatus = 0
                    mGetMaterial.returndescription = "素材類型錯誤，請輸入正確素材類型(圖片/影片)"
                    Call WriteLogFile(smLogFilePath, "[K_01_MaterialList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetMaterial))
                    Return JsonConvert.SerializeObject(mGetMaterial)
                End If

                If no >= 0 Then
                    If no <> 0 Then
                        sSqlWhere = sSqlWhere & " AND no=" & no
                    End If
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mGetMaterial.returnstatus = 0
                    mGetMaterial.returndescription = "素材編號錯誤，請輸入正確素材編號 "
                    Call WriteLogFile(smLogFilePath, "[K_01_MaterialList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetMaterial))
                    Return JsonConvert.SerializeObject(mGetMaterial)
                End If

                If titlename.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND title_name like '%" & titlename & "%'"
                End If
                If filename.Trim <> "" Then
                    sSqlWhere = sSqlWhere & " AND filename like '%" & filename & "%'"
                End If

                sSql = "SELECT * FROM material_t WHERE 0=0 " & sSqlWhere
                Dim adoMaterial As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoMaterialDataSet As New DataSet
                Dim nMaterialCount As Int32
                adoMaterial.Fill(adoMaterialDataSet, "material_t")
                nMaterialCount = adoMaterialDataSet.Tables("material_t").Rows.Count
                If nMaterialCount = 0 Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mGetMaterial.returnstatus = 0
                    mGetMaterial.returndescription = "查無資料"
                    Call WriteLogFile(smLogFilePath, "[K_01_MaterialList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetMaterial))
                    Return JsonConvert.SerializeObject(mGetMaterial)
                End If

                Dim mMateriallist As New List(Of Material_listModel)
                For ni = 0 To nMaterialCount - 1
                    '取得Material 資料
                    mMateriallist.Add(New Material_listModel() With {
                                .no = adoMaterialDataSet.Tables("material_t").Rows(ni)("no"),
                                .titlename = adoMaterialDataSet.Tables("material_t").Rows(ni)("title_name"),
                                .materialtype = adoMaterialDataSet.Tables("material_t").Rows(ni)("material_type"),
                                .playtime = adoMaterialDataSet.Tables("material_t").Rows(ni)("sec_of_time"),
                                .filename = adoMaterialDataSet.Tables("material_t").Rows(ni)("filename"),
                                .deletedate = adoMaterialDataSet.Tables("material_t").Rows(ni)("del_t")
                                })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetMaterial.returnstatus = 1
                mGetMaterial.returndescription = "成功"
                mGetMaterial.materiallist = mMateriallist
                Call WriteLogFile(smLogFilePath, "[K_01_MaterialList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetMaterial))
                Return JsonConvert.SerializeObject(mGetMaterial)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetMaterial.returnstatus = 0
                mGetMaterial.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[K_01_MaterialList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetMaterial))
                Return JsonConvert.SerializeObject(mGetMaterial)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[K_01_MaterialList]" & "[Exception] :" & "materialtype:" & materialtype & ";" & "titlename:" & titlename & ";" & "filename:" & filename & ";" & ex.Message)
            mGetMaterial.returnstatus = 0
            'mGetMaterial.returndescription = "取得素材檔設定資料異常 :" & ex.Message
            mGetMaterial.returndescription = "取得素材檔設定資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetMaterial)
        End Try
    End Function
    <WebMethod(Description:="素材設定")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function K_02_MaterialSet(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusUrlModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step1." & "[Input] :" & sJsonString)

            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料"
                mReturn.materialurl = ""
                Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" And objJoson("operatemode").ToString <> "D" And objJoson("operatemode").ToString <> "R" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式"
                    mReturn.materialurl = ""
                    Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                '檔名特殊符號過濾 [^%!&+'"?<>/\\]+
                Dim sSpecial As String = "^%!&+?<>/\\"
                Dim nSpecialCnt As Int32 = 0
                For li = 1 To Len(sSpecial)
                    nSpecialCnt = nSpecialCnt + InStr(objJoson("filename").ToString.Trim, Mid(sSpecial, li, 1))
                Next
                If nSpecialCnt > 0 Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "上傳檔名不可有特殊符號 ^%!&+?<>/\\ "
                    mReturn.materialurl = ""
                    Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                '取得編輯資料
                Dim mSetMaterial As New SetMaterialModel
                mSetMaterial.operatemode = objJoson("operatemode")
                If String.IsNullOrEmpty(objJoson("no").ToString.Trim) Then
                    mSetMaterial.no = 0
                Else
                    mSetMaterial.no = objJoson("no")
                End If
                If objJoson("operatemode").ToString = "C" Or objJoson("operatemode").ToString = "U" Then
                    mSetMaterial.titlename = objJoson("titlename")
                    mSetMaterial.materialtype = objJoson("materialtype")
                    mSetMaterial.playtime = objJoson("playtime")
                    mSetMaterial.filename = objJoson("filename")
                Else
                    mSetMaterial.titlename = ""
                    mSetMaterial.materialtype = 0
                    mSetMaterial.playtime = 0
                    mSetMaterial.filename = ""
                End If
                mSetMaterial.employee_sn = objJoson("employee_sn")
                If objJoson("operatemode").ToString <> "C" And mSetMaterial.no <= 0 Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "素材編號錯誤，請輸入正確素材編號 "
                    mReturn.materialurl = ""
                    Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                If objJoson("operatemode").ToString = "C" Or objJoson("operatemode").ToString = "U" Then
                    If String.IsNullOrEmpty(mSetMaterial.titlename.Trim) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "標題名稱錯誤，請輸入標題名稱，標題名稱不可超過100個文字長度"
                        mReturn.materialurl = ""
                        Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If mSetMaterial.titlename.Trim.Length > 100 Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "標題名稱錯誤，請輸入標題名稱，標題名稱不可超過100個文字長度"
                        mReturn.materialurl = ""
                        Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If mSetMaterial.materialtype <> 0 And mSetMaterial.materialtype <> 1 Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "素材類型錯誤，請輸入正確素材類型(圖片/影片)"
                        mReturn.materialurl = ""
                        Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If mSetMaterial.playtime < 5 Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "素材播放時間長度不可小於5秒"
                        mReturn.materialurl = ""
                        Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If mSetMaterial.playtime > 3600 Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "素材播放時間長度不可大於3600秒"
                        mReturn.materialurl = ""
                        Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    '檢查圖片解析度及大小
                    If mSetMaterial.materialtype = 0 Then
                        If UCase(Path.GetExtension(mSetMaterial.filename)) <> ".JPG" And UCase(Path.GetExtension(mSetMaterial.filename)) <> ".PNG" Then
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "素材圖片副檔名請為 PNG、JPG"
                            mReturn.materialurl = ""
                            Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    ElseIf mSetMaterial.materialtype = 1 Then
                        If UCase(Path.GetExtension(mSetMaterial.filename)) <> ".MP4" Then
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "素材影片副檔名請為 MP4"
                            mReturn.materialurl = ""
                            Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    End If
                    '檢查上傳檔案是否存在
                    If File.Exists(smPhysicalPath & mSetMaterial.filename) Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "上傳檔案失敗(上傳檔案不存在)"
                        mReturn.materialurl = ""
                        Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If

                '編輯資料
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim sSql As String = ""
                    Dim mEmp As New employee_t
                    Dim nEmpNo As Int32 = 0
                    If GetEmployeeData(adoConnection, mSetMaterial.employee_sn, "", mEmp) Then
                        nEmpNo = mEmp.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無操作員工工號"
                        mReturn.materialurl = ""
                        Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    If objJoson("operatemode").ToString = "C" Then
                        Dim mMaterial As New material_t
                        If GetMaterial(adoConnection, mSetMaterial.titlename.Trim, mMaterial) Then
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "新增失敗：標題名稱重複設定"
                            mReturn.materialurl = ""
                            Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    End If

                    sSql = "SELECT * FROM material_t WHERE no=" & mSetMaterial.no
                    Dim adoDaMaterial As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsMaterial As New DataSet
                    Dim adoDataRowMaterial As DataRow
                    Dim adoCbMaterial As New MySqlConnector.MySqlCommandBuilder(adoDaMaterial)
                    adoDaMaterial.Fill(adoDsMaterial, "material_t")
                    Dim nMaterialCnt As Long = adoDsMaterial.Tables("material_t").Rows.Count

                    Select Case mSetMaterial.operatemode
                        Case "C"
                            adoDaMaterial.InsertCommand = adoCbMaterial.GetInsertCommand()
                            adoDataRowMaterial = adoDsMaterial.Tables("material_t").NewRow
                            adoDataRowMaterial("title_name") = mSetMaterial.titlename
                            adoDataRowMaterial("material_type") = mSetMaterial.materialtype
                            adoDataRowMaterial("sec_of_time") = mSetMaterial.playtime
                            adoDataRowMaterial("filename") = mSetMaterial.filename
                            adoDataRowMaterial("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowMaterial("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowMaterial("del_t") = "1911-01-01"
                            adoDataRowMaterial("employee_num") = nEmpNo
                            adoDsMaterial.Tables("material_t").Rows.Add(adoDataRowMaterial)
                            adoDaMaterial.Update(adoDsMaterial.Tables("material_t"))
                            adoDsMaterial.Tables("material_t").AcceptChanges()
                        Case "U"
                            adoDaMaterial.UpdateCommand = adoCbMaterial.GetUpdateCommand
                            adoDataRowMaterial = adoDsMaterial.Tables("material_t").Rows(0)
                            adoDataRowMaterial("title_name") = mSetMaterial.titlename
                            adoDataRowMaterial("material_type") = mSetMaterial.materialtype
                            adoDataRowMaterial("sec_of_time") = mSetMaterial.playtime
                            adoDataRowMaterial("filename") = mSetMaterial.filename
                            adoDataRowMaterial("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowMaterial("employee_num") = nEmpNo
                            adoDaMaterial.Update(adoDsMaterial.Tables("material_t"))
                            adoDsMaterial.Tables("material_t").AcceptChanges()
                        Case "D"
                            adoDaMaterial.UpdateCommand = adoCbMaterial.GetUpdateCommand
                            adoDataRowMaterial = adoDsMaterial.Tables("material_t").Rows(0)
                            adoDataRowMaterial("del_t") = DateTime.Now.AddDays(10).ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowMaterial("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowMaterial("employee_num") = nEmpNo
                            adoDaMaterial.Update(adoDsMaterial.Tables("material_t"))
                            adoDsMaterial.Tables("material_t").AcceptChanges()
                            '同步刪除 播放清單中的素材資料(material_set_edit_t及 material_set_t)
                            Dim sDelSql As String = "DELETE FROM material_set_edit_t WHERE material_no=" & mSetMaterial.no
                            Dim adoTraDelCommand As New MySqlConnector.MySqlCommand
                            adoTraDelCommand.Connection = adoConnection
                            adoTraDelCommand.CommandTimeout = 0
                            adoTraDelCommand.CommandText = sDelSql
                            adoTraDelCommand.ExecuteNonQuery()
                            sDelSql = "DELETE FROM material_set_t WHERE material_no=" & mSetMaterial.no
                            adoTraDelCommand.CommandText = sDelSql
                            adoTraDelCommand.ExecuteNonQuery()
                            adoTraDelCommand.Dispose()
                        Case "R"
                            adoDaMaterial.UpdateCommand = adoCbMaterial.GetUpdateCommand
                            adoDataRowMaterial = adoDsMaterial.Tables("material_t").Rows(0)
                            adoDataRowMaterial("del_t") = "1911-01-01"
                            adoDataRowMaterial("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                            adoDataRowMaterial("employee_num") = nEmpNo
                            adoDaMaterial.Update(adoDsMaterial.Tables("material_t"))
                            adoDsMaterial.Tables("material_t").AcceptChanges()
                    End Select

                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    Select Case mSetMaterial.operatemode
                        Case "C"
                            mReturn.returnstatus = 1
                            mReturn.returndescription = "資料新增完成"
                            mReturn.materialurl = smUrlPath & mSetMaterial.filename
                        Case "U"
                            mReturn.returnstatus = 1
                            mReturn.returndescription = "資料更新完成"
                            mReturn.materialurl = smUrlPath & mSetMaterial.filename
                        Case "D"
                            mReturn.returnstatus = 1
                            mReturn.returndescription = "資料刪除完成"
                            mReturn.materialurl = ""
                        Case "R"
                            mReturn.returnstatus = 1
                            mReturn.returndescription = "資料取消刪除完成"
                            mReturn.materialurl = ""
                    End Select

                    Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    mReturn.materialurl = ""
                    Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[K_02_MaterialSet]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯素材設定資料異常 :" & ex.Message
            mReturn.returndescription = "編輯素材設定資料異常 : 請聯絡維護工程師"
            mReturn.materialurl = ""
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="送審素材資料列表")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function L_01_GetTurnPlayList(updateinfono As Int32, materialno As Int32) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetTurnPlay As New GetTurnPlayListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[L_01_GetTurnPlayList]" & "step1." & "[Input] : " & "updateinfono:" & updateinfono & ";" & "materialno:" & materialno)
            If updateinfono < 0 Then
                mGetTurnPlay.returnstatus = 0
                mGetTurnPlay.returndescription = "送審編號錯誤，請輸入正確的送審編號"
                Call WriteLogFile(smLogFilePath, "[L_01_GetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetTurnPlay))
                Return JsonConvert.SerializeObject(mGetTurnPlay)
            End If
            If materialno < 0 Then
                mGetTurnPlay.returnstatus = 0
                mGetTurnPlay.returndescription = "素材編號錯誤，請輸入正確的素材編號"
                Call WriteLogFile(smLogFilePath, "[L_01_GetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetTurnPlay))
                Return JsonConvert.SerializeObject(mGetTurnPlay)
            End If

            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '取得最新更新發布資訊
                If updateinfono = 0 Then
                    sSql = "SELECT * FROM update_info_edit_t ORDER BY update_date DESC"
                Else
                    sSql = "SELECT * FROM update_info_edit_t WHERE no=" & updateinfono
                End If
                Dim adoUpdateinfo As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoUpdateinfoDataSet As New DataSet
                adoUpdateinfo.Fill(adoUpdateinfoDataSet, "update_info_edit_t")
                Dim dUpdatedate As DateTime
                dUpdatedate = adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("update_date")
                Dim mIot As New iot_t
                Dim sIotInfo As String = ""
                If adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("iot_no") > 0 Then
                    If GetIot(adoConnection, adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("iot_no"), mIot) Then
                        Dim mFloor As New default_setting_t
                        If GetDefaultSetting(adoConnection, mIot.default_setting_no, mFloor) Then
                            sIotInfo = sIotInfo & mFloor.floor & "層"
                        End If
                        sIotInfo = "環控:" & sIotInfo & "/" & mIot.name & "/" & mIot.ip_address
                    Else
                        sIotInfo = "環控:未設定"
                    End If
                End If
                mGetTurnPlay.updateinfono = adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("no")
                mGetTurnPlay.Iotname = sIotInfo
                '取得最新更新列表
                If materialno = 0 Then
                    sSql = "SELECT * FROM material_set_edit_t WHERE update_info_edit_no=" & adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("no") & " ORDER BY sort_no DESC"
                Else
                    sSql = "SELECT * FROM material_set_edit_t WHERE update_info_edit_no=" & adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("no") & " AND material_no =" & materialno
                End If

                Dim adoMaterial As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoMaterialDataSet As New DataSet
                Dim nMaterialCount As Int32
                adoMaterial.Fill(adoMaterialDataSet, "material_set_edit_t")
                nMaterialCount = adoMaterialDataSet.Tables("material_set_edit_t").Rows.Count
                Dim mMateriallist As New List(Of TurnPlayListModel)
                For ni = 0 To nMaterialCount - 1
                    '取得素材
                    Dim mMaterial As New material_t
                    Dim bFlag As Boolean
                    bFlag = GetMaterial(adoConnection, adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("material_no"), mMaterial)
                    Dim dStartdt As DateTime = adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("play_start_date")
                    Dim dEnddt As DateTime = adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("play_end_date")
                    Dim sStartdt As String = ""
                    Dim sEnddt As String = ""
                    If dStartdt.ToString("yyyy-MM-dd") <> "1911-01-01" Then
                        sStartdt = dStartdt.ToString("yyyy-MM-dd")
                    End If
                    If dEnddt.ToString("yyyy-MM-dd") <> "1911-01-01" Then
                        sEnddt = dEnddt.ToString("yyyy-MM-dd")
                    End If

                    '取得Material 資料
                    mMateriallist.Add(New TurnPlayListModel() With {
                                .updateinfono = adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("update_info_edit_no"),
                                .materialno = adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("material_no"),
                                .titlename = mMaterial.title_name,
                                .materialtype = mMaterial.material_type,
                                .playtime = mMaterial.sec_of_time,
                                .filename = mMaterial.filename,
                                .start_date = sStartdt,
                                .end_date = sEnddt,
                                .start_time = adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("play_start_time"),
                                .end_time = adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("play_end_time"),
                                .sort_no = adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("sort_no")
                                })
                Next
                '回傳是否可以異動畫面
                Select Case adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("update_state")
                    Case 0
                        mGetTurnPlay.returnstatus = 2
                        mGetTurnPlay.returndescription = "畫面可異動"
                        mGetTurnPlay.updateinfo = ""
                    Case 1
                        mGetTurnPlay.returnstatus = 1
                        mGetTurnPlay.returndescription = "畫面不可異動"
                        mGetTurnPlay.updateinfo = "等待審核,更新送審日期 " & dUpdatedate.ToString("yyyy-MM-dd")
                    Case 8
                        mGetTurnPlay.returnstatus = 2
                        mGetTurnPlay.returndescription = "畫面可異動"
                        mGetTurnPlay.updateinfo = "您有新設定，需更新送審且審核過後才會發佈至伺服器"
                    Case 9
                        mGetTurnPlay.returnstatus = 2
                        mGetTurnPlay.returndescription = "畫面可異動"
                        mGetTurnPlay.updateinfo = "更新送審駁回"
                    Case Else
                        mGetTurnPlay.returnstatus = 1
                        mGetTurnPlay.returndescription = "畫面不可異動"
                        mGetTurnPlay.updateinfo = ""
                End Select
                mGetTurnPlay.turnplaylist = mMateriallist
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing

                Call WriteLogFile(smLogFilePath, "[L_01_GetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetTurnPlay))
                Return JsonConvert.SerializeObject(mGetTurnPlay)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetTurnPlay.returnstatus = 0
                mGetTurnPlay.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[L_01_GetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetTurnPlay))
                Return JsonConvert.SerializeObject(mGetTurnPlay)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[L_01_GetTurnPlayList]" & "[Exception] :" & "updateinfono:" & updateinfono & ";" & "materialno:" & materialno & ex.Message)
            mGetTurnPlay.returnstatus = 0
            'mGetTurnPlay.returndescription = "取得輪播設定列表資料異常 :" & ex.Message
            mGetTurnPlay.returndescription = "取得輪播設定列表資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetTurnPlay)
        End Try
    End Function
    <WebMethod(Description:="編輯送審素材資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function L_02_SetTurnPlayList(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料"
                Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)
                If objJoson("operatemode").ToString <> "C" And objJoson("operatemode").ToString <> "U" And objJoson("operatemode").ToString <> "D" And objJoson("operatemode").ToString <> "UP" And objJoson("operatemode").ToString <> "DOWN" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式"
                    Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                '取得編輯資料
                Dim PlaySet As New SetTurnPlayListModel
                PlaySet.operatemode = objJoson("operatemode")
                PlaySet.updateinfono = objJoson("updateinfono")
                PlaySet.materialno = objJoson("materialno")
                PlaySet.start_date = objJoson("start_date")
                PlaySet.end_date = objJoson("end_date")
                PlaySet.start_time = objJoson("start_time")
                PlaySet.end_time = objJoson("end_time")
                PlaySet.sort_no = objJoson("sort_no")
                PlaySet.employee_sn = objJoson("employee_sn")

                '資料欄位檢查
                If PlaySet.updateinfono <= 0 Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "送審編號錯誤，請輸入正確的送審編號"
                    Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If PlaySet.materialno <= 0 Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "素材編號錯誤，請輸入正確的素材編號"
                    Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                If String.IsNullOrEmpty(PlaySet.start_date) Then
                    PlaySet.start_date = "1911-01-01"
                Else
                    If IsDate(PlaySet.start_date.Trim) = False Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "請輸入正確播放起始日期格式"
                        Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If

                If String.IsNullOrEmpty(PlaySet.end_date) Then
                    PlaySet.end_date = "1911-01-01"
                Else
                    If IsDate(PlaySet.end_date.Trim) = False Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "請輸入正確播放結束日期格式"
                        Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If
                If String.IsNullOrEmpty(PlaySet.start_time) Then
                    PlaySet.start_time = " "
                Else
                    If IsDate(Left(PlaySet.start_time.Trim, 2) & ":" & Right(PlaySet.start_time.Trim, 2)) = False Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "請輸入正確播放起始時間格式"
                        Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If
                If String.IsNullOrEmpty(PlaySet.end_time) Then
                    PlaySet.end_time = " "
                Else
                    If IsDate(Left(PlaySet.end_time.Trim, 2) & ":" & Right(PlaySet.end_time.Trim, 2)) = False Then
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "請輸入正確播放結束時間格式"
                        Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                End If
                If PlaySet.sort_no < 0 Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "請輸入排序值0~100"
                    Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If PlaySet.sort_no > 100 Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "請輸入排序值0~100"
                    Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If String.IsNullOrEmpty(PlaySet.employee_sn.Trim) Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號"
                    Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                '編輯資料
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    '新增播放清單
                    Dim sSql As String = ""
                    Dim mEmp As New employee_t
                    Dim nEmpNo As Int32 = 0
                    If GetEmployeeData(adoConnection, PlaySet.employee_sn.Trim, "", mEmp) Then
                        nEmpNo = mEmp.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無操作員工工號"
                        Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    Dim mMaterial As New material_t
                    If GetMaterial(adoConnection, PlaySet.materialno, mMaterial) = False Then
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "素材編號錯誤，請輸入正確素材編號 "
                        Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If
                    '編輯素材檔
                    sSql = "SELECT * FROM material_set_edit_t WHERE update_info_edit_no=" & PlaySet.updateinfono & " AND material_no =" & PlaySet.materialno
                    Dim adoDaMaterial As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsMaterial As New DataSet
                    Dim adoDataRowMaterial As DataRow
                    Dim adoCbMaterial As New MySqlConnector.MySqlCommandBuilder(adoDaMaterial)
                    adoDaMaterial.Fill(adoDsMaterial, "material_set_edit_t")
                    If objJoson("operatemode").ToString = "C" Then
                        adoDaMaterial.InsertCommand = adoCbMaterial.GetInsertCommand()
                        adoDataRowMaterial = adoDsMaterial.Tables("material_set_edit_t").NewRow
                        adoDataRowMaterial("material_no") = PlaySet.materialno
                        adoDataRowMaterial("update_info_edit_no") = PlaySet.updateinfono
                        adoDataRowMaterial("play_start_date") = PlaySet.start_date
                        adoDataRowMaterial("play_end_date") = PlaySet.end_date
                        adoDataRowMaterial("play_start_time") = PlaySet.start_time
                        adoDataRowMaterial("play_end_time") = PlaySet.end_time
                        adoDataRowMaterial("sort_no") = PlaySet.sort_no
                        adoDataRowMaterial("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowMaterial("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowMaterial("employee_num") = nEmpNo
                        adoDsMaterial.Tables("material_set_edit_t").Rows.Add(adoDataRowMaterial)
                        adoDaMaterial.Update(adoDsMaterial.Tables("material_set_edit_t"))
                        adoDsMaterial.Tables("material_set_edit_t").AcceptChanges()
                    ElseIf objJoson("operatemode").ToString = "U" Then
                        adoDaMaterial.UpdateCommand = adoCbMaterial.GetUpdateCommand
                        adoDataRowMaterial = adoDsMaterial.Tables("material_set_edit_t").Rows(0)
                        adoDataRowMaterial("material_no") = PlaySet.materialno
                        adoDataRowMaterial("play_start_date") = PlaySet.start_date
                        adoDataRowMaterial("play_end_date") = PlaySet.end_date
                        adoDataRowMaterial("play_start_time") = PlaySet.start_time
                        adoDataRowMaterial("play_end_time") = PlaySet.end_time
                        adoDataRowMaterial("sort_no") = PlaySet.sort_no
                        adoDataRowMaterial("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowMaterial("employee_num") = nEmpNo
                        adoDaMaterial.Update(adoDsMaterial.Tables("material_set_edit_t"))
                        adoDsMaterial.Tables("material_set_edit_t").AcceptChanges()
                    ElseIf objJoson("operatemode").ToString = "UP" Then
                        sSql = "SELECT * FROM material_set_edit_t WHERE update_info_edit_no=" & PlaySet.updateinfono & " AND sort_no >" & adoDsMaterial.Tables("material_set_edit_t").Rows(0)("sort_no") & " ORDER BY sort_no "
                        Dim adoDaMaterialUP As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsMaterialUP As New DataSet
                        Dim adoDataRowMaterialUP As DataRow
                        Dim adoCbMaterialUP As New MySqlConnector.MySqlCommandBuilder(adoDaMaterialUP)
                        adoDaMaterialUP.Fill(adoDsMaterialUP, "material_set_edit_t")
                        Dim nSort As Int32 = 0
                        If adoDsMaterialUP.Tables("material_set_edit_t").Rows.Count > 0 Then
                            adoDataRowMaterialUP = adoDsMaterialUP.Tables("material_set_edit_t").Rows(0)
                            nSort = adoDataRowMaterialUP("sort_no")
                        Else
                            nSort = adoDsMaterial.Tables("material_set_edit_t").Rows(0)("sort_no")
                        End If
                        If nSort >= 100 Then
                            nSort = 100
                        Else
                            nSort = nSort + 1
                        End If

                        adoDaMaterial.UpdateCommand = adoCbMaterial.GetUpdateCommand
                        adoDataRowMaterial = adoDsMaterial.Tables("material_set_edit_t").Rows(0)
                        adoDataRowMaterial("sort_no") = nSort
                        adoDataRowMaterial("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowMaterial("employee_num") = nEmpNo
                        adoDaMaterial.Update(adoDsMaterial.Tables("material_set_edit_t"))
                        adoDsMaterial.Tables("material_set_edit_t").AcceptChanges()
                    ElseIf objJoson("operatemode").ToString = "DOWN" Then
                        sSql = "SELECT * FROM material_set_edit_t WHERE update_info_edit_no=" & PlaySet.updateinfono & " AND sort_no <" & adoDsMaterial.Tables("material_set_edit_t").Rows(0)("sort_no") & " ORDER BY sort_no DESC"
                        Dim adoDaMaterialDown As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoDsMaterialDown As New DataSet
                        Dim adoDataRowMaterialDown As DataRow
                        Dim adoCbMaterialDown As New MySqlConnector.MySqlCommandBuilder(adoDaMaterialDown)
                        adoDaMaterialDown.Fill(adoDsMaterialDown, "material_set_edit_t")
                        Dim nSort As Int32 = 0
                        If adoDsMaterialDown.Tables("material_set_edit_t").Rows.Count > 0 Then
                            adoDataRowMaterialDown = adoDsMaterialDown.Tables("material_set_edit_t").Rows(0)
                            nSort = adoDataRowMaterialDown("sort_no")
                        Else
                            nSort = adoDsMaterial.Tables("material_set_edit_t").Rows(0)("sort_no")
                        End If
                        If nSort <= 1 Then
                            nSort = 1
                        Else
                            nSort = nSort - 1
                        End If

                        adoDaMaterial.UpdateCommand = adoCbMaterial.GetUpdateCommand
                        adoDataRowMaterial = adoDsMaterial.Tables("material_set_edit_t").Rows(0)
                        adoDataRowMaterial("sort_no") = nSort
                        adoDataRowMaterial("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowMaterial("employee_num") = nEmpNo
                        adoDaMaterial.Update(adoDsMaterial.Tables("material_set_edit_t"))
                        adoDsMaterial.Tables("material_set_edit_t").AcceptChanges()
                    ElseIf objJoson("operatemode").ToString = "D" Then
                        Dim sDelSql As String = "DELETE FROM material_set_edit_t WHERE update_info_edit_no=" & PlaySet.updateinfono & " AND material_no =" & PlaySet.materialno
                        Dim adoTraDelCommand As New MySqlConnector.MySqlCommand
                        adoTraDelCommand.Connection = adoConnection
                        adoTraDelCommand.CommandTimeout = 0
                        adoTraDelCommand.CommandText = sDelSql
                        adoTraDelCommand.ExecuteNonQuery()
                        adoTraDelCommand.Dispose()
                    End If
                    '編輯送審
                    sSql = "SELECT * FROM update_info_edit_t WHERE no=" & PlaySet.updateinfono
                    Dim adoDaUpdateinfo As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsUpdateinfo As New DataSet
                    Dim adoDataRowUpdateinfo As DataRow
                    Dim adoCbUpdateinfo As New MySqlConnector.MySqlCommandBuilder(adoDaUpdateinfo)
                    adoDaUpdateinfo.Fill(adoDsUpdateinfo, "update_info_edit_t")
                    adoDaUpdateinfo.UpdateCommand = adoCbUpdateinfo.GetUpdateCommand
                    adoDataRowUpdateinfo = adoDsUpdateinfo.Tables("update_info_edit_t").Rows(0)
                    adoDataRowUpdateinfo("update_state") = 8
                    adoDataRowUpdateinfo("update_date") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowUpdateinfo("employee_num") = nEmpNo
                    adoDaUpdateinfo.Update(adoDsUpdateinfo.Tables("update_info_edit_t"))
                    adoDsUpdateinfo.Tables("update_info_edit_t").AcceptChanges()

                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 1
                    mReturn.returndescription = "資料處理完成"
                    Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[L_02_SetTurnPlayList]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯送審素材異常 :" & ex.Message
            mReturn.returndescription = "編輯送審素材異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="更新送審")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function L_02A_CheckTurnPlayList(updateinfono As Int32, employee_sn As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step1." & "[Input] :" & "updateinfono:" & updateinfono & ";" & "employee_sn:" & employee_sn)
            '資料欄位檢查
            If updateinfono <= 0 Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "送審編號錯誤，請輸入正確的送審編號"
                Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            If String.IsNullOrEmpty(employee_sn) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "查無操作員工工號"
                Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            '編輯資料
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '新增播放清單
                Dim sSql As String = ""
                Dim mEmp As New employee_t
                Dim nEmpNo As Int32 = 0
                If GetEmployeeData(adoConnection, employee_sn.Trim, "", mEmp) Then
                    nEmpNo = mEmp.no
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號"
                    Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                '編輯送審
                sSql = "SELECT * FROM update_info_edit_t WHERE no=" & updateinfono
                Dim adoDaUpdateinfo As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsUpdateinfo As New DataSet
                Dim adoDataRowUpdateinfo As DataRow
                Dim adoCbUpdateinfo As New MySqlConnector.MySqlCommandBuilder(adoDaUpdateinfo)
                adoDaUpdateinfo.Fill(adoDsUpdateinfo, "update_info_edit_t")
                If adoDsUpdateinfo.Tables("update_info_edit_t").Rows.Count <= 0 Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無更新送審資料"
                    Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoDaUpdateinfo.UpdateCommand = adoCbUpdateinfo.GetUpdateCommand
                    adoDataRowUpdateinfo = adoDsUpdateinfo.Tables("update_info_edit_t").Rows(0)
                    adoDataRowUpdateinfo("update_state") = 1
                    adoDataRowUpdateinfo("update_date") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowUpdateinfo("employee_num") = nEmpNo
                    adoDaUpdateinfo.Update(adoDsUpdateinfo.Tables("update_info_edit_t"))
                    adoDsUpdateinfo.Tables("update_info_edit_t").AcceptChanges()
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 1
                    mReturn.returndescription = "資料新增完成"
                    Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 0
                mReturn.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "[Exception] :" & "updateinfono:" & updateinfono & ";" & "employee_sn:" & employee_sn & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "更新送審異常 :" & ex.Message
            mReturn.returndescription = "更新送審異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="恢復伺服器版")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function L_02B_ReCoverTurnPlayList(employee_sn As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step1." & "[Input] :" & "employee_sn:" & employee_sn)
            '資料欄位檢查

            If String.IsNullOrEmpty(employee_sn) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "查無操作員工工號"
                Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            '編輯資料
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '新增播放清單
                Dim sSql As String = ""
                Dim mEmp As New employee_t
                Dim nEmpNo As Int32 = 0
                If GetEmployeeData(adoConnection, employee_sn.Trim, "", mEmp) Then
                    nEmpNo = mEmp.no
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號"
                    Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                Dim mUpdateinfo As New update_info_t
                If GetUpdate_info(adoConnection, mUpdateinfo) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無伺服器輪播設定資訊表"
                    Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                sSql = "SELECT * FROM update_info_edit_t WHERE no=0"
                Dim adoDaUpdateinfo As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsUpdateinfo As New DataSet
                Dim adoDataRowUpdateinfo As DataRow
                Dim adoCbUpdateinfo As New MySqlConnector.MySqlCommandBuilder(adoDaUpdateinfo)
                adoDaUpdateinfo.Fill(adoDsUpdateinfo, "update_info_edit_t")
                adoDaUpdateinfo.InsertCommand = adoCbUpdateinfo.GetInsertCommand
                adoDataRowUpdateinfo = adoDsUpdateinfo.Tables("update_info_edit_t").NewRow
                adoDataRowUpdateinfo("update_date") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                adoDataRowUpdateinfo("employee_num") = nEmpNo
                adoDataRowUpdateinfo("iot_no") = mUpdateinfo.iot_no
                adoDataRowUpdateinfo("update_state") = 0
                adoDsUpdateinfo.Tables("update_info_edit_t").Rows.Add(adoDataRowUpdateinfo)
                adoDaUpdateinfo.Update(adoDsUpdateinfo.Tables("update_info_edit_t"))
                adoDsUpdateinfo.Tables("update_info_edit_t").AcceptChanges()

                Dim mNewUpdateinfo As New update_info_edit_t
                If GetEditUpdate_info(adoConnection, mNewUpdateinfo) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "更新發佈資訊表新增失敗"
                    Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                '新增新增素材清單
                sSql = "SELECT * FROM material_set_edit_t WHERE update_info_edit_no=" & mNewUpdateinfo.no
                Dim adoDaMaterial As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsMaterial As New DataSet
                Dim adoDataRowMaterial As DataRow
                Dim adoCbMaterial As New MySqlConnector.MySqlCommandBuilder(adoDaMaterial)
                adoDaMaterial.Fill(adoDsMaterial, "material_set_edit_t")
                adoDaMaterial.InsertCommand = adoCbMaterial.GetInsertCommand()
                '查詢SEVER 發佈資訊表
                sSql = "SELECT * FROM material_set_t WHERE update_info_no=" & mUpdateinfo.no
                Dim adoDaNowMaterial As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsNowMaterial As New DataSet
                Dim adoCbNowMaterial As New MySqlConnector.MySqlCommandBuilder(adoDaNowMaterial)
                adoDaNowMaterial.Fill(adoDsNowMaterial, "material_set_t")
                For li = 0 To adoDsNowMaterial.Tables("material_set_t").Rows.Count - 1
                    adoDataRowMaterial = adoDsMaterial.Tables("material_set_edit_t").NewRow
                    adoDataRowMaterial("update_info_edit_no") = mNewUpdateinfo.no
                    adoDataRowMaterial("material_no") = adoDsNowMaterial.Tables("material_set_t").Rows(li)("material_no")
                    adoDataRowMaterial("play_start_date") = adoDsNowMaterial.Tables("material_set_t").Rows(li)("play_start_date")
                    adoDataRowMaterial("play_end_date") = adoDsNowMaterial.Tables("material_set_t").Rows(li)("play_end_date")
                    adoDataRowMaterial("play_start_time") = adoDsNowMaterial.Tables("material_set_t").Rows(li)("play_start_time")
                    adoDataRowMaterial("play_end_time") = adoDsNowMaterial.Tables("material_set_t").Rows(li)("play_end_time")
                    adoDataRowMaterial("sort_no") = adoDsNowMaterial.Tables("material_set_t").Rows(li)("sort_no")
                    adoDataRowMaterial("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowMaterial("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowMaterial("employee_num") = nEmpNo
                    adoDsMaterial.Tables("material_set_edit_t").Rows.Add(adoDataRowMaterial)
                Next
                adoDaMaterial.Update(adoDsMaterial.Tables("material_set_edit_t"))
                adoDsMaterial.Tables("material_set_edit_t").AcceptChanges()
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 1
                mReturn.returndescription = "資料新增完成"
                Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 0
                mReturn.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "[Exception] :" & "employee_sn:" & employee_sn & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "更新送審異常 :" & ex.Message
            mReturn.returndescription = "更新送審異常 : 請聯絡維護工程師" & ex.Message
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得輪播選取素材下拉選單")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function L_03_TurnPlayMaterialList() As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mTurnplayMateriallist As New GetTurnplayMateriallistModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim dNowdate As DateTime = Now.ToString("yyyy-MM-dd")
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[L_03_TurnPlayMaterialList]" & "step1." & "[Input] :" & "NULL")
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                sSql = "SELECT * FROM material_t WHERE del_t>='" & dNowdate & "' OR del_t like '%1911-01-01%' "
                Dim adoBc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoBcDataSet As New DataSet
                Dim nBcCount As Int32
                adoBc.Fill(adoBcDataSet, "material_t")
                nBcCount = adoBcDataSet.Tables("material_t").Rows.Count
                Dim mBclst As New List(Of TurnplayMateriallistModel)
                For ni = 0 To nBcCount - 1
                    mBclst.Add(New TurnplayMateriallistModel() With {
                                    .no = adoBcDataSet.Tables("material_t").Rows(ni)("no"),
                                    .titlename = adoBcDataSet.Tables("material_t").Rows(ni)("title_name"),
                                    .materialtype = adoBcDataSet.Tables("material_t").Rows(ni)("material_type"),
                                    .playtime = adoBcDataSet.Tables("material_t").Rows(ni)("sec_of_time"),
                                    .filename = adoBcDataSet.Tables("material_t").Rows(ni)("filename")
                                   })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mTurnplayMateriallist.returnstatus = 1
                mTurnplayMateriallist.returndescription = "成功"
                mTurnplayMateriallist.turnplaymateriallist = mBclst
                Call WriteLogFile(smLogFilePath, "[L_03_TurnPlayMaterialList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mTurnplayMateriallist))
                Return JsonConvert.SerializeObject(mTurnplayMateriallist)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mTurnplayMateriallist.returnstatus = 0
                mTurnplayMateriallist.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[L_03_TurnPlayMaterialList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mTurnplayMateriallist))
                Return JsonConvert.SerializeObject(mTurnplayMateriallist)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[L_03_TurnPlayMaterialList]" & "[Exception] :" & "NULL" & ";" & ex.Message)
            mTurnplayMateriallist.returnstatus = 0
            'mTurnplayMateriallist.returndescription = "取得輪播選取素材下拉選單異常 :" & ex.Message
            mTurnplayMateriallist.returndescription = "取得輪播選取素材下拉選單異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mTurnplayMateriallist)
        End Try

    End Function
    <WebMethod(Description:="取得環控列表清單")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function L_04_TurnPlayIotList(updateinfono As Int32) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim TurnPlayIotList As New GetTurnPlayIotListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim dNowdate As DateTime = Now.ToString("yyyy-MM-dd")
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[L_04_TurnPlayIotList]" & "step1." & "[Input] :" & "updateinfono:" & updateinfono)
            '資料欄位檢查
            If updateinfono <= 0 Then
                TurnPlayIotList.returnstatus = 0
                TurnPlayIotList.returndescription = "送審編號錯誤，請輸入正確的送審編號"
                Call WriteLogFile(smLogFilePath, "[L_04_TurnPlayIotList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(TurnPlayIotList))
                Return JsonConvert.SerializeObject(TurnPlayIotList)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                sSql = "SELECT * FROM iot_t WHERE status=1 "
                Dim adoBc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoBcDataSet As New DataSet
                Dim nBcCount As Int32
                adoBc.Fill(adoBcDataSet, "iot_t")
                nBcCount = adoBcDataSet.Tables("iot_t").Rows.Count
                Dim mBclst As New List(Of PlayIotlistModel)
                For ni = 0 To nBcCount - 1
                    Dim mFloor As New default_setting_t
                    Dim sFloor As String = ""
                    If GetDefaultSetting(adoConnection, adoBcDataSet.Tables("iot_t").Rows(ni)("default_setting_no"), mFloor) Then
                        sFloor = mFloor.floor & "層"
                    End If
                    Dim mUpdate_info As New update_info_edit_t
                    Dim nIot_no As Int32 = 0
                    Dim nSelectstatus As Int32 = 0
                    If GetEditUpdate_info(adoConnection, updateinfono, mUpdate_info) Then
                        nIot_no = mUpdate_info.iot_no
                    End If
                    If nIot_no = adoBcDataSet.Tables("iot_t").Rows(ni)("no") Then
                        nSelectstatus = 1
                    Else
                        nSelectstatus = 0
                    End If
                    mBclst.Add(New PlayIotlistModel() With {
                                    .updateinfono = mUpdate_info.no,
                                    .iotno = adoBcDataSet.Tables("iot_t").Rows(ni)("no"),
                                    .floor = sFloor,
                                    .name = adoBcDataSet.Tables("iot_t").Rows(ni)("name"),
                                    .ip_address = adoBcDataSet.Tables("iot_t").Rows(ni)("ip_address"),
                                    .selectstatus = nSelectstatus
                                   })
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                TurnPlayIotList.returnstatus = 1
                TurnPlayIotList.returndescription = "成功"
                TurnPlayIotList.iot_list = mBclst
                Call WriteLogFile(smLogFilePath, "[L_04_TurnPlayIotList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(TurnPlayIotList))
                Return JsonConvert.SerializeObject(TurnPlayIotList)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                TurnPlayIotList.returnstatus = 0
                TurnPlayIotList.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[L_04_TurnPlayIotList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(TurnPlayIotList))
                Return JsonConvert.SerializeObject(TurnPlayIotList)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[L_04_TurnPlayIotList]" & "[Exception] :" & "updateinfono:" & updateinfono & ";" & ex.Message)
            TurnPlayIotList.returnstatus = 0
            'TurnPlayIotList.returndescription = "取得環控列表清單異常 :" & ex.Message
            TurnPlayIotList.returndescription = "取得環控列表清單異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(TurnPlayIotList)
        End Try

    End Function
    <WebMethod(Description:="指定電子看板顯示環控")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function L_05_TurnPlayIotSet(updateinfono As Int32, iotno As Int32, employee_sn As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[L_05_TurnPlayIotSet]" & "step1." & "[Input] :" & "updateinfono:" & updateinfono & ";" & "iotno:" & iotno & ";" & "employee_sn:" & employee_sn)
            If updateinfono <= 0 Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "送審編號錯誤，請輸入正確的送審編號"
                Call WriteLogFile(smLogFilePath, "[L_05_TurnPlayIotSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            If String.IsNullOrEmpty(employee_sn) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "查無操作員工工號"
                Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            '判斷是否有輸入資料
            If iotno <= 0 Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "環控設備編號錯誤，請輸入正確的環控設備編號"
                Call WriteLogFile(smLogFilePath, "[L_05_TurnPlayIotSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '編輯資料
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim mEmp As New employee_t
                    Dim nEmpNo As Int32 = 0
                    If GetEmployeeData(adoConnection, employee_sn.Trim, "", mEmp) Then
                        nEmpNo = mEmp.no
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        mReturn.returnstatus = 0
                        mReturn.returndescription = "查無操作員工工號"
                        Call WriteLogFile(smLogFilePath, "[L_02A_CheckTurnPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                        Return JsonConvert.SerializeObject(mReturn)
                    End If

                    Dim sUpdateSql As String = ""
                    Dim adoTraUpateCommand As New MySqlConnector.MySqlCommand
                    adoTraUpateCommand.Connection = adoConnection
                    adoTraUpateCommand.CommandTimeout = 0
                    sUpdateSql = "UPDATE update_info_edit_t SET update_state=8, update_date='" & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") & "' ,employee_num='" & nEmpNo & "' , iot_no=" & iotno & " WHERE no =" & updateinfono
                    adoTraUpateCommand.CommandText = sUpdateSql
                    adoTraUpateCommand.ExecuteNonQuery()
                    adoTraUpateCommand.Dispose()
                    adoTraUpateCommand = Nothing
                    mReturn.returnstatus = 1
                    mReturn.returndescription = "資料設定完成"
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    Call WriteLogFile(smLogFilePath, "[L_05_TurnPlayIotSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗"
                    Call WriteLogFile(smLogFilePath, "[L_05_TurnPlayIotSet]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[L_05_TurnPlayIotSet]" & "[Exception] :" & "updateinfono:" & updateinfono & ";" & "iotno:" & iotno & ";" & "employee_sn:" & employee_sn & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "編輯素材設定資料異常 :" & ex.Message
            mReturn.returndescription = "編輯素材設定資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得最新播放清單")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function L_06_GetNewPlayList(updateinfono As Int32, playlistmode As Int32) As String
        '變數宣告
        Dim sSql As String = "" 'SQL 語法
        Dim NewPlayList As New GetNewPlayListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t
        Dim sReUpdateSql As String = ""

        Try
            Call WriteLogFile(smLogFilePath, "[L_06_GetNewPlayList]" & "step1." & "[Input] :" & "updateinfono:" & updateinfono & ";" & "playlistmode:" & playlistmode)
            If updateinfono < 0 Then
                NewPlayList.returnstatus = 0
                NewPlayList.returndescription = "播放清單編號錯誤，請輸入正確的播放清單編號"
                Call WriteLogFile(smLogFilePath, "[L_06_GetNewPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(NewPlayList))
                Return JsonConvert.SerializeObject(NewPlayList)
            End If
            If playlistmode < 1 And playlistmode > 3 Then
                NewPlayList.returnstatus = 0
                NewPlayList.returndescription = "播放模式錯誤"
                Call WriteLogFile(smLogFilePath, "[L_06_GetNewPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(NewPlayList))
                Return JsonConvert.SerializeObject(NewPlayList)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                Dim nUpdateNo As Int32 = 0
                Dim nNewUpdateNo As Int32 = 0
                Dim nIotno As Int32 = 0
                If playlistmode = 1 Then
                    Dim mUpdate_info As New update_info_edit_t
                    If GetEditUpdate_info(adoConnection, mUpdate_info) Then
                        nNewUpdateNo = mUpdate_info.no
                        nIotno = mUpdate_info.iot_no
                    End If
                ElseIf playlistmode = 2 Then
                    Dim mUpdate_info As New update_info_t
                    If GetUpdate_info(adoConnection, mUpdate_info) Then
                        nNewUpdateNo = mUpdate_info.no
                        nIotno = mUpdate_info.iot_no
                    End If
                End If
                nUpdateNo = nNewUpdateNo
                '比對播放清單編號
                Dim mNow_Play_info As New now_play_info_t
                If GetNowplayInfo(adoConnection, nUpdateNo, playlistmode, mNow_Play_info) = False Then
                    '設定updateinfono = 0 取得初始值
                    updateinfono = 0
                    '更新播放清單編號
                    Dim sUSql As String = ""
                    Dim adoPlayUpateCommand As New MySqlConnector.MySqlCommand
                    adoPlayUpateCommand.Connection = adoConnection
                    adoPlayUpateCommand.CommandTimeout = 0
                    sUSql = "UPDATE now_play_info_t SET  nowplayno=" & nUpdateNo & " , playmode=" & playlistmode & " WHERE playmode=" & playlistmode
                    sReUpdateSql = sUSql
                    adoPlayUpateCommand.CommandText = sUSql
                    adoPlayUpateCommand.ExecuteNonQuery()
                    adoPlayUpateCommand.Dispose()
                    adoPlayUpateCommand = Nothing
                    'adoConnection.Close()
                    'adoConnection.Open()
                End If

                Dim mMaterial As New material_t
                Dim mBclst As New List(Of NewplaylistModel)

                If playlistmode = 1 Then
                    If updateinfono = 0 Then
                        sSql = "SELECT * FROM material_set_edit_t WHERE update_info_edit_no=" & nUpdateNo & " ORDER BY sort_no DESC "
                    Else
                        sSql = "SELECT * FROM material_set_edit_t WHERE update_info_edit_no=" & nUpdateNo & " AND material_no<>" & updateinfono & " ORDER BY mod_t "
                    End If
                ElseIf playlistmode = 2 Then
                    If updateinfono = 0 Then
                        sSql = "SELECT * FROM material_set_t WHERE update_info_no=" & nUpdateNo & " ORDER BY sort_no DESC "
                    Else
                        sSql = "SELECT * FROM material_set_t WHERE update_info_no=" & nUpdateNo & " AND material_no<>" & updateinfono & " ORDER BY mod_t "
                    End If
                End If

                Dim adoDaMaterial As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsMaterial As New DataSet
                Dim adoDataRowMaterial As DataRow
                Dim adoCbMaterial As New MySqlConnector.MySqlCommandBuilder(adoDaMaterial)
                adoDaMaterial.Fill(adoDsMaterial, "material_set_t")
                Dim li As Int32
                Dim dPlay_start_date As DateTime
                Dim dPlay_end_date As DateTime
                Dim sPlay_start_time As String = ""
                Dim sPlay_end_time As String = ""
                Dim bPlayFlag As Boolean = True
                For li = 0 To adoDsMaterial.Tables("material_set_t").Rows.Count - 1
                    dPlay_start_date = adoDsMaterial.Tables("material_set_t").Rows(li)("play_start_date")
                    dPlay_end_date = adoDsMaterial.Tables("material_set_t").Rows(li)("play_end_date")
                    sPlay_start_time = adoDsMaterial.Tables("material_set_t").Rows(li)("play_start_time")
                    sPlay_end_time = adoDsMaterial.Tables("material_set_t").Rows(li)("play_end_time")
                    If dPlay_start_date.ToString("yyyy-MM-dd") = "1911-01-01" Then
                        bPlayFlag = True
                        If dPlay_end_date.ToString("yyyy-MM-dd") = "1911-01-01" Then
                            bPlayFlag = True
                        Else
                            If DateTime.Now.ToString("yyyy-MM-dd") <= dPlay_end_date.ToString("yyyy-MM-dd") Then
                                bPlayFlag = True
                            Else
                                bPlayFlag = False
                            End If
                        End If
                    Else
                        If DateTime.Now.ToString("yyyy-MM-dd") >= dPlay_start_date.ToString("yyyy-MM-dd") Then
                            bPlayFlag = True
                            If dPlay_end_date.ToString("yyyy-MM-dd") = "1911-01-01" Then
                                bPlayFlag = True
                            Else
                                If DateTime.Now.ToString("yyyy-MM-dd") <= dPlay_end_date.ToString("yyyy-MM-dd") Then
                                    bPlayFlag = True
                                Else
                                    bPlayFlag = False
                                End If
                            End If
                        Else
                            bPlayFlag = False
                        End If
                    End If

                    If bPlayFlag = True Then
                        If sPlay_start_time.Trim = "" Then
                            bPlayFlag = True
                            If sPlay_end_time.Trim = "" Then
                                bPlayFlag = True
                            Else
                                If DateTime.Now.ToString("HHmm") <= sPlay_end_time Then
                                    bPlayFlag = True
                                Else
                                    bPlayFlag = False
                                End If
                            End If
                        Else
                            If DateTime.Now.ToString("HHmm") >= sPlay_start_time.Trim Then
                                bPlayFlag = True
                                If sPlay_end_time.Trim = "" Then
                                    bPlayFlag = True
                                Else
                                    If DateTime.Now.ToString("HHmm") <= sPlay_end_time.Trim Then
                                        bPlayFlag = True
                                    Else
                                        bPlayFlag = False
                                    End If
                                End If
                            Else
                                bPlayFlag = False
                            End If
                        End If
                    End If
                    If bPlayFlag Then
                        If GetMaterial(adoConnection, adoDsMaterial.Tables("material_set_t").Rows(li)("material_no"), mMaterial) Then
                            mBclst.Add(New NewplaylistModel() With {
                                                                    .materialsetno = mMaterial.no,
                                                                    .titlename = mMaterial.title_name,
                                                                    .materialtype = mMaterial.material_type,
                                                                    .playtime = mMaterial.sec_of_time,
                                                                    .filename = mMaterial.filename
                                                                   })
                        Else
                            mBclst.Add(New NewplaylistModel() With {
                                    .materialsetno = 0,
                                    .titlename = "",
                                    .materialtype = 0,
                                    .playtime = 0,
                                    .filename = ""
                                    })
                        End If
                        sReUpdateSql = "Update : " & sSql
                        adoDaMaterial.UpdateCommand = adoCbMaterial.GetUpdateCommand
                        adoDataRowMaterial = adoDsMaterial.Tables("material_set_t").Rows(li)
                        adoDataRowMaterial("mod_t") = DateTime.Now.AddSeconds(li + 6).ToString("yyyy-MM-dd HH:mm:ss")
                        adoDaMaterial.Update(adoDsMaterial.Tables("material_set_t"))
                        adoDsMaterial.Tables("material_set_t").AcceptChanges()
                    End If

                Next

                If updateinfono <> 0 Then
                    If playlistmode = 1 Then
                        sSql = "SELECT * FROM material_set_edit_t WHERE update_info_edit_no=" & nUpdateNo & " AND material_no = " & updateinfono & " ORDER BY mod_t "
                    ElseIf playlistmode = 2 Then
                        sSql = "SELECT * FROM material_set_t WHERE update_info_no=" & nUpdateNo & " AND material_no = " & updateinfono & " ORDER BY mod_t "
                    End If
                    Dim adoBc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoBcDataSet As New DataSet
                    adoBc.Fill(adoBcDataSet, "material_set_t")

                    If GetMaterial(adoConnection, updateinfono, mMaterial) Then
                        mBclst.Add(New NewplaylistModel() With {
                                                                .materialsetno = mMaterial.no,
                                                                .titlename = mMaterial.title_name,
                                                                .materialtype = mMaterial.material_type,
                                                                .playtime = mMaterial.sec_of_time,
                                                                .filename = mMaterial.filename
                                                               })
                    Else
                        mBclst.Add(New NewplaylistModel() With {
                                .materialsetno = 0,
                                .titlename = "",
                                .materialtype = 0,
                                .playtime = 0,
                                .filename = ""
                                })
                    End If
                    li = li + 1

                    '更新狀態
                    Dim sModdate As String = Now.AddSeconds(li + 6).ToString("yyyy-MM-dd HH:mm:ss")
                    Dim sUpdateSql As String = ""
                    Dim adoTraUpateCommand As New MySqlConnector.MySqlCommand
                    adoTraUpateCommand.Connection = adoConnection
                    adoTraUpateCommand.CommandTimeout = 0
                    If playlistmode = 1 Then
                        sUpdateSql = "UPDATE material_set_edit_t SET mod_t='" & sModdate & "' WHERE update_info_edit_no=" & nUpdateNo & " AND material_no = " & updateinfono
                    ElseIf playlistmode = 2 Then
                        sUpdateSql = "UPDATE material_set_t SET  mod_t='" & sModdate & "' WHERE update_info_no=" & nUpdateNo & " AND material_no = " & updateinfono
                    End If
                    sReUpdateSql = sUpdateSql
                    adoTraUpateCommand.CommandText = sUpdateSql
                    adoTraUpateCommand.ExecuteNonQuery()
                    adoTraUpateCommand.Dispose()
                    adoTraUpateCommand = Nothing
                    'adoConnection.Close()
                    'adoConnection.Open()
                End If

                If mBclst.Count = 0 Then
                    NewPlayList.returnstatus = 1
                    NewPlayList.returndescription = "電子看板素材尚未設定"
                    NewPlayList.iotno = nIotno
                    Call WriteLogFile(smLogFilePath, "[L_06_GetNewPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(NewPlayList))
                    Return JsonConvert.SerializeObject(NewPlayList)
                End If

                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                NewPlayList.returnstatus = 1
                NewPlayList.returndescription = "成功"
                NewPlayList.iotno = nIotno
                NewPlayList.newplaylist = mBclst
                Call WriteLogFile(smLogFilePath, "[L_06_GetNewPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(NewPlayList))
                Return JsonConvert.SerializeObject(NewPlayList)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                NewPlayList.returnstatus = 0
                NewPlayList.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[L_06_GetNewPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(NewPlayList))
                Return JsonConvert.SerializeObject(NewPlayList)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[L_06_GetNewPlayList]" & "[Exception] :" & "updateinfono:" & updateinfono & ";" & "playlistmode:" & playlistmode & ";" & ex.Message & ":" & sReUpdateSql)
            NewPlayList.returnstatus = 0
            'NewPlayList.returndescription = "取得最新播放清單異常 :" & ex.Message
            NewPlayList.returndescription = "取得最新播放清單異常,請聯絡維護工程師"
            Return JsonConvert.SerializeObject(NewPlayList)
        End Try
    End Function
    <WebMethod(Description:="取得最新環控數據")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function L_07_GetIotData(iotno As Int32) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim NewIotList As New GetIotDataModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[L_07_GetIotData]" & "step1." & "[Input] :" & "iotno:" & iotno)
            If iotno < 0 Then
                NewIotList.returnstatus = 0
                NewIotList.returndescription = "環控設備編號錯誤，請輸入正確的環控設備編號"
                Call WriteLogFile(smLogFilePath, "[L_07_GetIotData]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(NewIotList))
                Return JsonConvert.SerializeObject(NewIotList)
            End If

            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫

                sSql = "SELECT * FROM iot_record_t WHERE iot_no= " & iotno & " ORDER BY created_t DESC  Limit 5"
                Dim adoBc As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoBcDataSet As New DataSet
                Dim nBcCount As Int32
                adoBc.Fill(adoBcDataSet, "iot_record_t")
                nBcCount = adoBcDataSet.Tables("iot_record_t").Rows.Count
                Dim mBclst As New List(Of NewplaylistModel)
                For ni = 0 To nBcCount - 1
                    Dim nIotType As Int32
                    Dim nStatus As Int32
                    nIotType = adoBcDataSet.Tables("iot_record_t").Rows(ni)("iot_type")
                    nStatus = adoBcDataSet.Tables("iot_record_t").Rows(ni)("status")
                    Dim mIot As New iot_t

                    Select Case nIotType
                        Case 1 'hcho 
                            If nStatus = 0 Then '異常
                                If GetIot(adoConnection, iotno, mIot) Then
                                    NewIotList.hcho_alert = Math.Round(mIot.hcho_replace, 2)
                                Else
                                    NewIotList.hcho_alert = 0.3
                                End If
                            Else
                                NewIotList.hcho_alert = Math.Round(adoBcDataSet.Tables("iot_record_t").Rows(ni)("return_value"), 3)
                            End If

                        Case 2 'co2t
                            If nStatus = 0 Then '異常
                                If GetIot(adoConnection, iotno, mIot) Then
                                    NewIotList.co2_alert = CInt(mIot.co2_replace)
                                Else
                                    NewIotList.co2_alert = 820
                                End If
                            Else
                                NewIotList.co2_alert = CInt(adoBcDataSet.Tables("iot_record_t").Rows(ni)("return_value"))
                            End If

                        Case 3 'pm10
                            If nStatus = 0 Then '異常
                                If GetIot(adoConnection, iotno, mIot) Then
                                    NewIotList.pm10_alert = CInt(mIot.pm10_replace)
                                Else
                                    NewIotList.pm10_alert = 101
                                End If
                            Else
                                NewIotList.pm10_alert = CInt(adoBcDataSet.Tables("iot_record_t").Rows(ni)("return_value"))
                            End If

                        Case 4 'temperature
                            If nStatus = 0 Then '異常
                                If GetIot(adoConnection, iotno, mIot) Then
                                    NewIotList.temperature_alert = Math.Round(mIot.temperature_replace, 1)
                                Else
                                    NewIotList.temperature_alert = 28
                                End If
                            Else
                                NewIotList.temperature_alert = Math.Round(adoBcDataSet.Tables("iot_record_t").Rows(ni)("return_value"), 1)
                            End If

                        Case 5 'humidity
                            If nStatus = 0 Then '異常
                                If GetIot(adoConnection, iotno, mIot) Then
                                    NewIotList.humidity_alert = CInt(mIot.humidity_replace)
                                Else
                                    NewIotList.humidity_alert = 60
                                End If
                            Else
                                NewIotList.humidity_alert = CInt(adoBcDataSet.Tables("iot_record_t").Rows(ni)("return_value"))
                            End If

                    End Select
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                NewIotList.returnstatus = 1
                NewIotList.returndescription = "成功"
                Call WriteLogFile(smLogFilePath, "[L_07_GetIotData]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(NewIotList))
                Return JsonConvert.SerializeObject(NewIotList)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                NewIotList.returnstatus = 0
                NewIotList.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[L_07_GetIotData]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(NewIotList))
                Return JsonConvert.SerializeObject(NewIotList)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[L_07_GetIotData]" & "[Exception] :" & "iotno:" & iotno & ";" & ex.Message)
            NewIotList.returnstatus = 0
            'NewIotList.returndescription = "取得最新環控數據異常 :" & ex.Message
            NewIotList.returndescription = "取得最新環控數據異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(NewIotList)
        End Try
    End Function
    <WebMethod(Description:="查詢更新素材資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function L_08_GetCheckPlayList() As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mGetTurnPlay As New GetUpdateTurnPlayListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[L_08_GetCheckPlayList]" & "step1." & "[Input] : NULL ")

            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '取得最新更新發布資訊
                sSql = "SELECT * FROM update_info_edit_t ORDER BY update_date DESC"
                Dim adoUpdateinfo As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoUpdateinfoDataSet As New DataSet
                adoUpdateinfo.Fill(adoUpdateinfoDataSet, "update_info_edit_t")
                If adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("update_state") = 1 Then
                    Dim dUpdatedate As DateTime
                    dUpdatedate = adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("update_date")
                    Dim mIot As New iot_t
                    Dim sIotInfo As String = ""
                    If adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("iot_no") > 0 Then
                        If GetIot(adoConnection, adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("iot_no"), mIot) Then
                            Dim mFloor As New default_setting_t
                            If GetDefaultSetting(adoConnection, mIot.default_setting_no, mFloor) Then
                                sIotInfo = sIotInfo & mFloor.floor & "層"
                            End If
                            sIotInfo = "環控:" & sIotInfo & "/" & mIot.name & "/" & mIot.ip_address
                        Else
                            sIotInfo = "環控:未設定"
                        End If
                    End If
                    mGetTurnPlay.updateinfono = adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("no")
                    mGetTurnPlay.Iotname = sIotInfo
                    '取得最新更新列表
                    sSql = "SELECT * FROM material_set_edit_t WHERE update_info_edit_no=" & adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("no") & " ORDER BY sort_no DESC"
                    Dim adoMaterial As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoMaterialDataSet As New DataSet
                    Dim nMaterialCount As Int32
                    adoMaterial.Fill(adoMaterialDataSet, "material_set_edit_t")
                    nMaterialCount = adoMaterialDataSet.Tables("material_set_edit_t").Rows.Count
                    Dim mMateriallist As New List(Of UpdateTurnPlayListModel)
                    For ni = 0 To nMaterialCount - 1
                        '取得素材
                        Dim mMaterial As New material_t
                        Dim bFlag As Boolean
                        bFlag = GetMaterial(adoConnection, adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("material_no"), mMaterial)
                        Dim dStartdt As DateTime = adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("play_start_date")
                        Dim dEnddt As DateTime = adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("play_end_date")
                        Dim sStartdt As String = ""
                        Dim sEnddt As String = ""
                        If dStartdt.ToString("yyyy-MM-dd") <> "1911-01-01" Then
                            sStartdt = dStartdt.ToString("yyyy-MM-dd")
                        End If
                        If dEnddt.ToString("yyyy-MM-dd") <> "1911-01-01" Then
                            sEnddt = dEnddt.ToString("yyyy-MM-dd")
                        End If
                        '取得Material 資料
                        mMateriallist.Add(New UpdateTurnPlayListModel() With {
                                    .titlename = mMaterial.title_name,
                                    .materialtype = mMaterial.material_type,
                                    .playtime = mMaterial.sec_of_time,
                                    .filename = mMaterial.filename,
                                    .start_date = sStartdt,
                                    .end_date = sEnddt,
                                    .start_time = adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("play_start_time"),
                                    .end_time = adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("play_end_time"),
                                    .sort_no = adoMaterialDataSet.Tables("material_set_edit_t").Rows(ni)("sort_no")
                                    })
                    Next
                    mGetTurnPlay.turnplaylist = mMateriallist
                Else
                    sSql = "SELECT * FROM update_info_t ORDER BY update_date DESC"
                    Dim adoUpdateinfoNone As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoUpdateinfoNoneDataSet As New DataSet
                    adoUpdateinfoNone.Fill(adoUpdateinfoNoneDataSet, "update_info_t")

                    Dim dUpdatedateNone As DateTime
                    dUpdatedateNone = adoUpdateinfoNoneDataSet.Tables("update_info_t").Rows(0)("update_date")
                    Dim mIotNone As New iot_t
                    Dim sIotInfoNone As String = ""
                    If adoUpdateinfoNoneDataSet.Tables("update_info_t").Rows(0)("iot_no") > 0 Then
                        If GetIot(adoConnection, adoUpdateinfoNoneDataSet.Tables("update_info_t").Rows(0)("iot_no"), mIotNone) Then
                            Dim mFloorNone As New default_setting_t
                            If GetDefaultSetting(adoConnection, mIotNone.default_setting_no, mFloorNone) Then
                                sIotInfoNone = sIotInfoNone & mFloorNone.floor & "層"
                            End If
                            sIotInfoNone = "環控:" & sIotInfoNone & "/" & mIotNone.name & "/" & mIotNone.ip_address
                        Else
                            sIotInfoNone = "環控:未設定"
                        End If
                    End If
                    mGetTurnPlay.updateinfono = adoUpdateinfoNoneDataSet.Tables("update_info_t").Rows(0)("no")
                    mGetTurnPlay.Iotname = sIotInfoNone
                    '取得最新更新列表
                    sSql = "SELECT * FROM material_set_t WHERE update_info_no=" & adoUpdateinfoNoneDataSet.Tables("update_info_t").Rows(0)("no") & " ORDER BY sort_no DESC"
                    Dim adoMaterial As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoMaterialDataSet As New DataSet
                    Dim nMaterialCount As Int32
                    adoMaterial.Fill(adoMaterialDataSet, "material_set_t")
                    nMaterialCount = adoMaterialDataSet.Tables("material_set_t").Rows.Count
                    Dim mMateriallist As New List(Of UpdateTurnPlayListModel)
                    For ni = 0 To nMaterialCount - 1
                        '取得素材
                        Dim mMaterial As New material_t
                        Dim bFlag As Boolean
                        bFlag = GetMaterial(adoConnection, adoMaterialDataSet.Tables("material_set_t").Rows(ni)("material_no"), mMaterial)
                        Dim dStartdt As DateTime = adoMaterialDataSet.Tables("material_set_t").Rows(ni)("play_start_date")
                        Dim dEnddt As DateTime = adoMaterialDataSet.Tables("material_set_t").Rows(ni)("play_end_date")
                        Dim sStartdt As String = ""
                        Dim sEnddt As String = ""
                        If dStartdt.ToString("yyyy-MM-dd") <> "1911-01-01" Then
                            sStartdt = dStartdt.ToString("yyyy-MM-dd")
                        End If
                        If dStartdt.ToString("yyyy-MM-dd") <> "1911-01-01" Then
                            sEnddt = dEnddt.ToString("yyyy-MM-dd")
                        End If
                        '取得Material 資料
                        mMateriallist.Add(New UpdateTurnPlayListModel() With {
                                    .titlename = mMaterial.title_name,
                                    .materialtype = mMaterial.material_type,
                                    .playtime = mMaterial.sec_of_time,
                                    .filename = mMaterial.filename,
                                    .start_date = sStartdt,
                                    .end_date = sEnddt,
                                    .start_time = adoMaterialDataSet.Tables("material_set_t").Rows(ni)("play_start_time"),
                                    .end_time = adoMaterialDataSet.Tables("material_set_t").Rows(ni)("play_end_time"),
                                    .sort_no = adoMaterialDataSet.Tables("material_set_t").Rows(ni)("sort_no")
                                    })
                    Next
                    mGetTurnPlay.turnplaylist = mMateriallist
                End If

                '回傳是否可以異動畫面
                Select Case adoUpdateinfoDataSet.Tables("update_info_edit_t").Rows(0)("update_state")
                    Case 0
                        mGetTurnPlay.returnstatus = 1
                        mGetTurnPlay.returndescription = "畫面不可異動"
                        mGetTurnPlay.updateinfo = "無更新發佈審核"
                    Case 1
                        mGetTurnPlay.returnstatus = 2
                        mGetTurnPlay.returndescription = "畫面可異動"
                        mGetTurnPlay.updateinfo = "您有新設定需審核，需更新發佈才會儲存至伺服器更新設定"
                    Case 8
                        mGetTurnPlay.returnstatus = 1
                        mGetTurnPlay.returndescription = "畫面不可異動"
                        mGetTurnPlay.updateinfo = "無更新發佈審核"
                    Case 9
                        mGetTurnPlay.returnstatus = 1
                        mGetTurnPlay.returndescription = "畫面不可異動"
                        mGetTurnPlay.updateinfo = "無更新發佈審核"
                    Case Else
                        mGetTurnPlay.returnstatus = 1
                        mGetTurnPlay.returndescription = "畫面不可異動"
                        mGetTurnPlay.updateinfo = ""
                End Select

                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing

                Call WriteLogFile(smLogFilePath, "[L_08_GetCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetTurnPlay))
                Return JsonConvert.SerializeObject(mGetTurnPlay)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mGetTurnPlay.returnstatus = 0
                mGetTurnPlay.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[L_08_GetCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mGetTurnPlay))
                Return JsonConvert.SerializeObject(mGetTurnPlay)
            End If

        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[L_08_GetCheckPlayList]" & "[Exception] :" & ex.Message)
            mGetTurnPlay.returnstatus = 0
            'mGetTurnPlay.returndescription = "取得輪播設定列表資料異常 :" & ex.Message
            mGetTurnPlay.returndescription = "取得輪播設定列表資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mGetTurnPlay)
        End Try
    End Function
    <WebMethod(Description:="發佈更新素材資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function L_08A_SetCheckPlayList(updateinfono As Int32, employee_sn As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[L_08A_SetCheckPlayList]" & "step1." & "[Input] :" & "updateinfono:" & updateinfono & ";" & "employee_sn:" & employee_sn)
            '資料欄位檢查
            If updateinfono <= 0 Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "發佈更新編號錯誤，請輸入正確的發佈更新編號"
                Call WriteLogFile(smLogFilePath, "[L_08A_SetCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            If String.IsNullOrEmpty(employee_sn) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "查無操作員工工號"
                Call WriteLogFile(smLogFilePath, "[L_08A_SetCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            '編輯資料
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '新增播放清單
                Dim sSql As String = ""
                Dim mEmp As New employee_t
                Dim nEmpNo As Int32 = 0
                If GetEmployeeData(adoConnection, employee_sn.Trim, "", mEmp) Then
                    nEmpNo = mEmp.no
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號"
                    Call WriteLogFile(smLogFilePath, "[L_08A_SetCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                Dim mUpdateinfo As New update_info_edit_t
                If GetEditUpdate_info(adoConnection, updateinfono, mUpdateinfo) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無更新輪播設定資訊表"
                    Call WriteLogFile(smLogFilePath, "[L_08A_SetCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                sSql = "SELECT * FROM update_info_t WHERE no=0"
                Dim adoDaUpdateinfo As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsUpdateinfo As New DataSet
                Dim adoDataRowUpdateinfo As DataRow
                Dim adoCbUpdateinfo As New MySqlConnector.MySqlCommandBuilder(adoDaUpdateinfo)
                adoDaUpdateinfo.Fill(adoDsUpdateinfo, "update_info_t")
                adoDaUpdateinfo.InsertCommand = adoCbUpdateinfo.GetInsertCommand
                adoDataRowUpdateinfo = adoDsUpdateinfo.Tables("update_info_t").NewRow
                adoDataRowUpdateinfo("update_date") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                adoDataRowUpdateinfo("employee_num") = nEmpNo
                adoDataRowUpdateinfo("iot_no") = mUpdateinfo.iot_no
                adoDsUpdateinfo.Tables("update_info_t").Rows.Add(adoDataRowUpdateinfo)
                adoDaUpdateinfo.Update(adoDsUpdateinfo.Tables("update_info_t"))
                adoDsUpdateinfo.Tables("update_info_t").AcceptChanges()

                Dim mNewUpdateinfo As New update_info_t
                If GetUpdate_info(adoConnection, mNewUpdateinfo) = False Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "更新發佈資訊表新增失敗"
                    Call WriteLogFile(smLogFilePath, "[L_08A_SetCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                '新增新增素材清單
                sSql = "SELECT * FROM material_set_t WHERE update_info_no=" & mNewUpdateinfo.no
                Dim adoDaMaterial As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsMaterial As New DataSet
                Dim adoDataRowMaterial As DataRow
                Dim adoCbMaterial As New MySqlConnector.MySqlCommandBuilder(adoDaMaterial)
                adoDaMaterial.Fill(adoDsMaterial, "material_set_t")
                adoDaMaterial.InsertCommand = adoCbMaterial.GetInsertCommand()
                '查詢發佈資訊表
                sSql = "SELECT * FROM material_set_edit_t WHERE update_info_edit_no=" & mUpdateinfo.no
                Dim adoDaNowMaterial As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsNowMaterial As New DataSet
                Dim adoCbNowMaterial As New MySqlConnector.MySqlCommandBuilder(adoDaNowMaterial)
                adoDaNowMaterial.Fill(adoDsNowMaterial, "material_set_edit_t")
                For li = 0 To adoDsNowMaterial.Tables("material_set_edit_t").Rows.Count - 1
                    adoDataRowMaterial = adoDsMaterial.Tables("material_set_t").NewRow
                    adoDataRowMaterial("update_info_no") = mNewUpdateinfo.no
                    adoDataRowMaterial("material_no") = adoDsNowMaterial.Tables("material_set_edit_t").Rows(li)("material_no")
                    adoDataRowMaterial("play_start_date") = adoDsNowMaterial.Tables("material_set_edit_t").Rows(li)("play_start_date")
                    adoDataRowMaterial("play_end_date") = adoDsNowMaterial.Tables("material_set_edit_t").Rows(li)("play_end_date")
                    adoDataRowMaterial("play_start_time") = adoDsNowMaterial.Tables("material_set_edit_t").Rows(li)("play_start_time")
                    adoDataRowMaterial("play_end_time") = adoDsNowMaterial.Tables("material_set_edit_t").Rows(li)("play_end_time")
                    adoDataRowMaterial("sort_no") = adoDsNowMaterial.Tables("material_set_edit_t").Rows(li)("sort_no")
                    adoDataRowMaterial("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowMaterial("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowMaterial("employee_num") = nEmpNo
                    adoDsMaterial.Tables("material_set_t").Rows.Add(adoDataRowMaterial)
                Next
                adoDaMaterial.Update(adoDsMaterial.Tables("material_set_t"))
                adoDsMaterial.Tables("material_set_t").AcceptChanges()
                '更新狀態
                Dim sUpdateSql As String = ""
                Dim adoTraUpateCommand As New MySqlConnector.MySqlCommand
                adoTraUpateCommand.Connection = adoConnection
                adoTraUpateCommand.CommandTimeout = 0
                sUpdateSql = "UPDATE update_info_edit_t SET update_state=0 WHERE no=" & updateinfono
                adoTraUpateCommand.CommandText = sUpdateSql
                adoTraUpateCommand.ExecuteNonQuery()
                adoTraUpateCommand.Dispose()
                adoTraUpateCommand = Nothing

                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 1
                mReturn.returndescription = "資料新增完成"
                Call WriteLogFile(smLogFilePath, "[L_08A_SetCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 0
                mReturn.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[L_08A_SetCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[L_08A_SetCheckPlayList]" & "[Exception] :" & "updateinfono:" & updateinfono & ";" & "employee_sn:" & employee_sn & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "發佈更新素材資料異常 :" & ex.Message
            mReturn.returndescription = "發佈更新素材資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取消更新素材資料")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function L_08B_CancelCheckPlayList(updateinfono As Int32, employee_sn As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[L_08B_CancelCheckPlayList]" & "step1." & "[Input] :" & "updateinfono:" & updateinfono & ";" & "employee_sn:" & employee_sn)
            '資料欄位檢查
            If updateinfono <= 0 Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "發佈更新編號編號錯誤，請輸入正確的發佈更新編號編號"
                Call WriteLogFile(smLogFilePath, "[L_08B_CancelCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            If String.IsNullOrEmpty(employee_sn) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "查無操作員工工號"
                Call WriteLogFile(smLogFilePath, "[L_08B_CancelCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
            '編輯資料
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '新增播放清單
                Dim sSql As String = ""
                Dim mEmp As New employee_t
                Dim nEmpNo As Int32 = 0
                If GetEmployeeData(adoConnection, employee_sn.Trim, "", mEmp) Then
                    nEmpNo = mEmp.no
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無操作員工工號"
                    Call WriteLogFile(smLogFilePath, "[L_08B_CancelCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

                '編輯送審
                sSql = "SELECT * FROM update_info_edit_t WHERE no=" & updateinfono
                Dim adoDaUpdateinfo As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsUpdateinfo As New DataSet
                Dim adoDataRowUpdateinfo As DataRow
                Dim adoCbUpdateinfo As New MySqlConnector.MySqlCommandBuilder(adoDaUpdateinfo)
                adoDaUpdateinfo.Fill(adoDsUpdateinfo, "update_info_edit_t")
                If adoDsUpdateinfo.Tables("update_info_edit_t").Rows.Count <= 0 Then
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "查無發佈更新資料"
                    Call WriteLogFile(smLogFilePath, "[L_08B_CancelCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoDaUpdateinfo.UpdateCommand = adoCbUpdateinfo.GetUpdateCommand
                    adoDataRowUpdateinfo = adoDsUpdateinfo.Tables("update_info_edit_t").Rows(0)
                    adoDataRowUpdateinfo("update_state") = 9
                    adoDataRowUpdateinfo("update_date") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    adoDataRowUpdateinfo("employee_num") = nEmpNo
                    adoDaUpdateinfo.Update(adoDsUpdateinfo.Tables("update_info_edit_t"))
                    adoDsUpdateinfo.Tables("update_info_edit_t").AcceptChanges()

                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 1
                    mReturn.returndescription = "資料新增完成"
                    Call WriteLogFile(smLogFilePath, "[L_08B_CancelCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReturn.returnstatus = 0
                mReturn.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[L_08B_CancelCheckPlayList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[L_08B_CancelCheckPlayList]" & "[Exception] :" & "updateinfono:" & updateinfono & ";" & "employee_sn:" & employee_sn & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "取消更新素材資料異常 :" & ex.Message
            mReturn.returndescription = "取消更新素材資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="LineAlert訊息")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function M_01_LineAlert(AlertMessage As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim httpClient As HttpClient = New HttpClient()
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[M_01_LineAlert]" & "step1." & "[Input] :" & "AlertMessage:" & AlertMessage)
            If String.IsNullOrEmpty(AlertMessage) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "LineAlert訊息 不可為空白"
                Call WriteLogFile(smLogFilePath, "[M_01_LineAlert]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                httpClient.DefaultRequestHeaders.Accept.Add(New MediaTypeWithQualityHeaderValue("application/x-www-form-urlencoded"))
                httpClient.DefaultRequestHeaders.Authorization = New AuthenticationHeaderValue("Bearer", "inGJpLNqVOz6ULMZAn8puAXPffSfyasTVcZYiRjIbDZ")
                Dim content = New Dictionary(Of String, String)()
                content.Add("message", AlertMessage)
                httpClient.PostAsync("https://notify-api.line.me/api/notify", New FormUrlEncodedContent(content))
                mReturn.returnstatus = 1
                mReturn.returndescription = "LineAlert訊息發布完成"
                Call WriteLogFile(smLogFilePath, "[M_01_LineAlert]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[M_01_LineAlert]" & "[Exception] :" & "AlertMessage:" & AlertMessage & ";" & ex.Message)
            mReturn.returnstatus = 0
            'mReturn.returndescription = "取消更新素材資料異常 :" & ex.Message
            mReturn.returndescription = "LineAlert訊息資料異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="媽媽房批次開卡")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function M_02_SetRoomAccBatch() As String
        '變數宣告
        Dim sSql As String = "" 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mReaderOpen As New SetReaderOpenModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim adoConnection As New MySqlConnector.MySqlConnection
        Dim mMessage As New messagecode_t

        Try
            Call WriteLogFile(smLogFilePath, "[M_02_SetRoomAccBatch]" & "step1." & "[Input] :" & "NULL")
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                sSql = " Select * From customer_companion_t Where  And check_out_t <='" & DateTime.Now.ToString("yyyy-MM-dd") & "'  order by card_serial_num"
                Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDataSet As New DataSet
                adoAdapter.Fill(adoDataSet, "TmpCode")
                Dim nIpCnt As Int32 = adoDataSet.Tables("TmpCode").Rows.Count
                For nj = 0 To adoDataSet.Tables("TmpCode").Rows.Count - 1
                    Dim saccess_card_no = adoDataSet.Tables("TmpCode").Rows(nj)("access_card_no")
                    Call wsWeakControl.E05_SetAccessControlMachineCardContent("192.168.33.68", 1621, adoDataSet.Tables("TmpCode").Rows(nj)("card_serial_num"), Mid(saccess_card_no.Trim, 1, 5), Mid(saccess_card_no.Trim, 7, 5), "0", "1")
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderOpen.returnstatus = 1
                mReaderOpen.returndescription = "成功"
                Call WriteLogFile(smLogFilePath, "[M_02_SetRoomAccBatch]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mReaderOpen.returnstatus = 0
                mReaderOpen.returndescription = "資料庫開啟失敗"
                Call WriteLogFile(smLogFilePath, "[M_02_SetRoomAccBatch]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReaderOpen))
                Return JsonConvert.SerializeObject(mReaderOpen)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[M_02_SetRoomAccBatch]" & "[Exception] :" & "NULL" & ";" & ex.Message)
            mReaderOpen.returnstatus = 0
            'mReaderOpen.returndescription = "公區批次開卡異常 :" & ex.Message
            mReaderOpen.returndescription = "公區批次開卡異常 : 請聯絡維護工程師" & ex.Message
            Return JsonConvert.SerializeObject(mReaderOpen)
        End Try
    End Function
    <WebMethod(Description:="取得寶寶照護儀表板資訊")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function N_01_GetBabyList(babystatus_code As Int32) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mBabyList As New GetBabyListModel
        Dim sDateStart As String = DateTime.Now.AddDays(1).ToString("yyyy-MM-dd")
        Dim sDateEnd As String = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
        Dim adoConnection As New MySqlConnector.MySqlConnection

        Try
            Call WriteLogFile(smLogFilePath, "[N_01_GetBabyList]" & "step1." & "[Input] :" & "babystatus_code:" & babystatus_code)
            '判斷輸入值
            If String.IsNullOrEmpty(babystatus_code) Then
                mBabyList.returnstatus = 0
                mBabyList.returndescription = "寶寶狀態代碼錯誤，請設定一個寶寶狀態"
                Call WriteLogFile(smLogFilePath, "[N_01_GetBabyList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyList))
                Return JsonConvert.SerializeObject(mBabyList)
            End If
            If babystatus_code < 0 Then
                mBabyList.returnstatus = 0
                mBabyList.returndescription = "寶寶狀態代碼錯誤，請設定正確寶寶狀態" 'M1026
                Call WriteLogFile(smLogFilePath, "[N_01_GetBabyList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyList))
                Return JsonConvert.SerializeObject(mBabyList)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '取得房間狀態列表
                If babystatus_code = 0 Then
                    sSql = "SELECT no,room_no FROM room_list_t ORDER BY room_no"
                Else
                    sSql = "SELECT no,room_no FROM room_list_t ORDER BY room_no"
                End If
                Dim adoRoom As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoRoomDataSet As New DataSet
                Dim nRoomCount As Int32
                Dim mListBaby As New List(Of BabyListDataModel)
                adoRoom.Fill(adoRoomDataSet, "room_list_t")
                nRoomCount = adoRoomDataSet.Tables("room_list_t").Rows.Count

                For ni = 0 To nRoomCount - 1
                    '取得入住者(媽媽)資訊
                    sSql = "SELECT * FROM customer_mama_t WHERE room_list_no=" & adoRoomDataSet.Tables("room_list_t").Rows(ni)("no") &
                           " AND check_in_t<='" & sDateStart & "' AND check_out_t>='" & sDateEnd & "'   ORDER BY check_in_t"
                    Dim adoCustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoCustomerDataSet As New DataSet
                    Dim nCustomerCount As Int32
                    adoCustomer.Fill(adoCustomerDataSet, "customer_mama_t")
                    nCustomerCount = adoCustomerDataSet.Tables("customer_mama_t").Rows.Count
                    Dim dCheckIn As DateTime
                    Dim dCheckOut As DateTime
                    For nj = 0 To nCustomerCount - 1
                        '媽媽入出住日期
                        dCheckIn = adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("check_in_t")
                        dCheckOut = adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("check_out_t")
                        '取得寶寶主要檔案資訊(baby_main_t)
                        sSql = "SELECT * 
                                FROM baby_main_t 
                                WHERE mm_no=" & adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("no") & " ORDER BY no"
                        Dim nBabyMainCount As Int32 = 0
                        Dim adoBabyMain As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                        Dim adoBabyMainDataSet As New DataSet
                        adoBabyMain.Fill(adoBabyMainDataSet, "baby_main_t")
                        nBabyMainCount = adoBabyMainDataSet.Tables("baby_main_t").Rows.Count
                        If nBabyMainCount > 0 Then
                            For nk = 0 To nBabyMainCount - 1
                                '取得寶寶基本紀錄(baby_basic_t)
                                sSql = "SELECT * 
                                FROM baby_basic_t 
                                WHERE bm_no=" & adoBabyMainDataSet.Tables("baby_main_t").Rows(nk)("no") & " ORDER BY created_t DESC LIMIT 1"
                                Dim adoBabyBasic As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoBabyBasicDataSet As New DataSet
                                adoBabyBasic.Fill(adoBabyBasicDataSet, "baby_basic_t")
                                Dim nTemperature As Double
                                Dim nHeartbeat As Int32
                                Dim nBreathe As Int32
                                If adoBabyBasicDataSet.Tables("baby_basic_t").Rows.Count > 0 Then
                                    nTemperature = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("body_temperature")
                                    nHeartbeat = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("heartbeat")
                                    nBreathe = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("breathe")
                                Else
                                    nTemperature = 0
                                    nHeartbeat = 0
                                    nBreathe = 0
                                End If

                                '取得寶寶大小便排泄紀錄(baby_excretion_t)
                                sSql = "SELECT * 
                                FROM baby_excretion_t 
                                WHERE bm_no=" & adoBabyMainDataSet.Tables("baby_main_t").Rows(nk)("no") & " ORDER BY record_t DESC LIMIT 1"
                                Dim adoBabyExcretion As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoBabyExcretionDataSet As New DataSet
                                adoBabyExcretion.Fill(adoBabyExcretionDataSet, "baby_excretion_t")
                                Dim dExcretion_record_t As DateTime
                                If adoBabyExcretionDataSet.Tables("baby_excretion_t").Rows.Count > 0 Then
                                    dExcretion_record_t = adoBabyExcretionDataSet.Tables("baby_excretion_t").Rows(0)("record_t")
                                Else
                                    dExcretion_record_t = Now
                                End If

                                '取得寶寶奶量紀錄(baby_milk_t)
                                sSql = "SELECT * 
                                FROM baby_milk_t 
                                WHERE bm_no=" & adoBabyMainDataSet.Tables("baby_main_t").Rows(nk)("no") & " ORDER BY breastmilk_start DESC LIMIT 1"
                                Dim adoBabyMilk As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                                Dim adoBabyMilkDataSet As New DataSet
                                adoBabyMilk.Fill(adoBabyMilkDataSet, "baby_milk_t")
                                Dim dMilk_record_t As DateTime
                                If adoBabyMilkDataSet.Tables("baby_milk_t").Rows.Count > 0 Then
                                    dMilk_record_t = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(0)("breastmilk_start")
                                Else
                                    dMilk_record_t = Now
                                End If


                                Dim sGender As String = "M"
                                Dim sBabyName As String = ""
                                Dim dBirthday As DateTime
                                Dim nDaysOfBirth As Int32 = 0
                                dBirthday = adoBabyMainDataSet.Tables("baby_main_t").Rows(nk)("birthday")
                                nDaysOfBirth = DateDiff(DateInterval.Day, dBirthday.Date, Now.Date) + 1
                                sGender = adoBabyMainDataSet.Tables("baby_main_t").Rows(nk)("gender")
                                If sGender = "F" Then
                                    sBabyName = adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("name") & "之女"
                                Else
                                    sBabyName = adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("name") & "之男"
                                End If

                                mListBaby.Add(New BabyListDataModel() With {
                                        .room_no = adoRoomDataSet.Tables("room_list_t").Rows(ni)("room_no"),
                                        .mama_id = adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("id_card_no"),
                                        .mama_name = adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("name"),
                                        .baby_name = sBabyName,
                                        .baby_no = adoBabyMainDataSet.Tables("baby_main_t").Rows(nk)("no"),
                                        .gender = sGender,
                                        .temperature = nTemperature,
                                        .heartbeat = nHeartbeat,
                                        .breathe = nBreathe,
                                        .excretion_record_t = dExcretion_record_t.ToString("yyyy-MM-dd HH:mm:ss"),
                                        .milk_record_t = dMilk_record_t.ToString("yyyy-MM-dd HH:mm:ss"),
                                        .days_of_birth = nDaysOfBirth,
                                        .check_in_t = dCheckIn.ToString("yyyy-MM-dd HH:mm:ss"),
                                        .check_out_t = dCheckOut.ToString("yyyy-MM-dd HH:mm:ss"),
                                        .parity_order = adoBabyMainDataSet.Tables("baby_main_t").Rows(nk)("parity_order"),
                                        .milk_brand = adoBabyMainDataSet.Tables("baby_main_t").Rows(nk)("milk_brand"),
                                        .milk_type = adoBabyMainDataSet.Tables("baby_main_t").Rows(nk)("milk_type")
                                        })
                            Next
                        Else
                            mListBaby.Add(New BabyListDataModel() With {
                                .room_no = adoRoomDataSet.Tables("room_list_t").Rows(ni)("room_no"),
                                .mama_id = adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("id_card_no"),
                                .mama_name = adoCustomerDataSet.Tables("customer_mama_t").Rows(nj)("name"),
                                .baby_name = "",
                                .baby_no = 0,
                                .gender = "M",
                                .temperature = 0,
                                .heartbeat = 0,
                                .breathe = 0,
                                .excretion_record_t = "1911-01-01 00:00:00",
                                .milk_record_t = "1911-01-01 00:00:00",
                                .days_of_birth = 0,
                                .check_in_t = "1911-01-01 00:00:00",
                                .check_out_t = "1911-01-01 00:00:00"
                                })
                        End If

                    Next
                Next
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mBabyList.returnstatus = 1
                mBabyList.returndescription = "成功"
                mBabyList.babylist = mListBaby
                Call WriteLogFile(smLogFilePath, "[N_01_GetBabyList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyList))
                Return JsonConvert.SerializeObject(mBabyList)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mBabyList.returnstatus = 0
                mBabyList.returndescription = "開啟資料庫失敗" 'M0002
                Call WriteLogFile(smLogFilePath, "[N_01_GetBabyList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyList))
                Return JsonConvert.SerializeObject(mBabyList)
            End If


        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[N_01_GetBabyList]" & "[Exception] :" & "babystatus_code:" & babystatus_code & ";" & ex.Message)
            mBabyList.returnstatus = 0
            'mRoomList.returndescription = "取得寶寶照護儀表板資訊異常 :" & ex.Message
            mBabyList.returndescription = "取得寶寶照護儀表板資訊異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mBabyList)
        End Try
    End Function
    <WebMethod(Description:="取得寶寶護理紀錄列表")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function N_02_GetBabyBasicList(baby_no As Int32, start_t As String, end_t As String) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mBabyBasicList As New GetGetBabyBasicListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection

        Try
            Call WriteLogFile(smLogFilePath, "[N_02_GetBabyBasicList]" & "step1." & "[Input] :" & "baby_no:" & baby_no & "start_t:" & start_t & "end_t:" & end_t)
            '判斷輸入值
            If baby_no <= 0 Then
                mBabyBasicList.returnstatus = 0
                mBabyBasicList.returndescription = "寶寶編號錯誤，請設定一個寶寶編號"
                Call WriteLogFile(smLogFilePath, "[N_02_GetBabyBasicList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyBasicList))
                Return JsonConvert.SerializeObject(mBabyBasicList)
            Else
                sSqlWhere = sSqlWhere & " AND bm_no=" & baby_no
            End If
            If String.IsNullOrEmpty(start_t) Then
                mBabyBasicList.returnstatus = 0
                mBabyBasicList.returndescription = "查詢起始時間錯誤，請設定一個查詢起始時間"
                Call WriteLogFile(smLogFilePath, "[N_02_GetBabyBasicList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyBasicList))
                Return JsonConvert.SerializeObject(mBabyBasicList)
            Else
                If Mid(start_t, 1, 4) <> "1911" Then
                    sSqlWhere = sSqlWhere & " AND record_t>='" & start_t.Trim & "'"
                End If
            End If
            If String.IsNullOrEmpty(end_t) Then
                mBabyBasicList.returnstatus = 0
                mBabyBasicList.returndescription = "查詢結束時間錯誤，請設定一個查詢結束時間"
                Call WriteLogFile(smLogFilePath, "[N_02_GetBabyBasicList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyBasicList))
                Return JsonConvert.SerializeObject(mBabyBasicList)
            Else
                If Mid(end_t, 1, 4) <> "1911" Then
                    sSqlWhere = sSqlWhere & " AND record_t<='" & end_t.Trim & "'"
                End If
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '取得寶寶護理紀錄
                sSql = "SELECT * FROM baby_basic_t WHERE 0=0 " & sSqlWhere & " ORDER BY record_t DESC "
                Dim adoBabyBasic As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoBabyBasicDataSet As New DataSet
                Dim nBabyBasicCount As Int32
                Dim mListBabyBasic As New List(Of BabyBasicListDataModel)
                adoBabyBasic.Fill(adoBabyBasicDataSet, "baby_basic_t")
                nBabyBasicCount = adoBabyBasicDataSet.Tables("baby_basic_t").Rows.Count
                If nBabyBasicCount > 0 Then
                    For ni = 0 To nBabyBasicCount - 1
                        Dim dRecord_t As DateTime
                        Dim sUmbilical_descr As String = ""
                        Dim sSkin_descr As String = ""
                        Dim sBirthmark_descr As String = ""
                        Dim sRash_descr As String = ""
                        Dim sModr_descr As String = ""
                        Dim sInfect_descr As String = ""
                        '臍部檢查紀錄
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_normal") = 0 Then
                            sUmbilical_descr = sUmbilical_descr & "正常 / "
                        Else
                            sUmbilical_descr = sUmbilical_descr & "不正常 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_fall_off") = 0 Then
                            sUmbilical_descr = sUmbilical_descr & "臍帶未脫落 / "
                        Else
                            sUmbilical_descr = sUmbilical_descr & "臍帶已脫落 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_hernia") = 0 Then
                            sUmbilical_descr = sUmbilical_descr & ""
                        Else
                            sUmbilical_descr = sUmbilical_descr & " 有疑似臍疝氣 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_wet") = 0 Then
                            sUmbilical_descr = sUmbilical_descr & "乾燥 / "
                        Else
                            sUmbilical_descr = sUmbilical_descr & "溼 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_wet") = 0 Then
                            sUmbilical_descr = sUmbilical_descr & ""
                        Else
                            sUmbilical_descr = sUmbilical_descr & "有分泌物 / "
                            sUmbilical_descr = sUmbilical_descr & "分泌物:" & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_secretion_color") & " : " & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_secretion_quantity") & " / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_exudate") = 0 Then
                            sUmbilical_descr = sUmbilical_descr & ""
                        Else
                            sUmbilical_descr = sUmbilical_descr & "有淡黃滲液 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_oozing_blood") = 0 Then
                            sUmbilical_descr = sUmbilical_descr & ""
                        Else
                            sUmbilical_descr = sUmbilical_descr & "有滲血 / "
                            sUmbilical_descr = sUmbilical_descr & "滲血顏色:" & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_ob_color") & " : " & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_ob_quantity") & " / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_swelling") = 0 Then
                            sUmbilical_descr = sUmbilical_descr & ""
                        Else
                            sUmbilical_descr = sUmbilical_descr & "有紅腫 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_peculiar_smell") = 0 Then
                            sUmbilical_descr = sUmbilical_descr & ""
                        Else
                            sUmbilical_descr = sUmbilical_descr & "有異味 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_polyp") = 0 Then
                            sUmbilical_descr = sUmbilical_descr & ""
                        Else
                            sUmbilical_descr = sUmbilical_descr & "有瘜肉 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_descr").ToString.Trim = "" Then
                            sUmbilical_descr = sUmbilical_descr & ""
                        Else
                            sUmbilical_descr = sUmbilical_descr & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uc_descr").ToString.Trim & " / "
                        End If
                        '皮膚狀態
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("skin_peeling") = 0 Then
                            sSkin_descr = sSkin_descr & ""
                        Else
                            sSkin_descr = sSkin_descr & "脫皮 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("skin_dry") = 0 Then
                            sSkin_descr = sSkin_descr & ""
                        Else
                            sSkin_descr = sSkin_descr & "乾燥 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("skin_plump") = 0 Then
                            sSkin_descr = sSkin_descr & ""
                        Else
                            sSkin_descr = sSkin_descr & "飽滿 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("skin_et") = 0 Then
                            sSkin_descr = sSkin_descr & ""
                        Else
                            sSkin_descr = sSkin_descr & "毒性紅斑 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("skin_pustules") = 0 Then
                            sSkin_descr = sSkin_descr & ""
                        Else
                            sSkin_descr = sSkin_descr & "膿疱  / "
                        End If
                        Select Case adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("skin_color")
                            Case "Y"
                                sSkin_descr = sSkin_descr & "黃 / "
                            Case "PY"
                                sSkin_descr = sSkin_descr & "粉黃 / "
                            Case "P"
                                sSkin_descr = sSkin_descr & "粉紅 / "
                            Case "W "
                                sSkin_descr = sSkin_descr & " 蒼白/ "
                            Case Else
                                sSkin_descr = sSkin_descr & ""
                        End Select
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("jaundice") = 0 Then
                            sSkin_descr = sSkin_descr & ""
                        Else
                            sSkin_descr = sSkin_descr & "黃疸指數(mg/dl)" & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("jaundice").ToString.Trim & " / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("skin_descr").ToString.Trim = "" Then
                            sSkin_descr = sSkin_descr & ""
                        Else
                            sSkin_descr = sSkin_descr & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("skin_descr").ToString.Trim & " / "
                        End If
                        '胎記紀錄
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("acrocyanosis_flag") = 0 Then
                            sBirthmark_descr = sBirthmark_descr & ""
                        Else
                            sBirthmark_descr = sBirthmark_descr & "肢端發紺 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("hemangioma_flag") = 0 Then
                            sBirthmark_descr = sBirthmark_descr & ""
                        Else
                            sBirthmark_descr = sBirthmark_descr & "血管瘤 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("vp_flag") = 0 Then
                            sBirthmark_descr = sBirthmark_descr & ""
                        Else
                            sBirthmark_descr = sBirthmark_descr & "血管斑 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("cal_macules_flag") = 0 Then
                            sBirthmark_descr = sBirthmark_descr & ""
                        Else
                            sBirthmark_descr = sBirthmark_descr & "咖啡牛奶斑 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("pigmentation_flag") = 0 Then
                            sBirthmark_descr = sBirthmark_descr & ""
                        Else
                            sBirthmark_descr = sBirthmark_descr & "色斑 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("birthmark").ToString.Trim = "" Then
                            sBirthmark_descr = sBirthmark_descr & ""
                        Else
                            sBirthmark_descr = sBirthmark_descr & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("birthmark").ToString.Trim & " / "
                        End If
                        '紅疹紀錄
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("rash_face") = 0 Then
                            sRash_descr = sRash_descr & ""
                        Else
                            sRash_descr = sRash_descr & "臉 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("rash_hand") = 0 Then
                            sRash_descr = sRash_descr & ""
                        Else
                            sRash_descr = sRash_descr & "手 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("rash_foot") = 0 Then
                            sRash_descr = sRash_descr & ""
                        Else
                            sRash_descr = sRash_descr & "腳 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("rash_body") = 0 Then
                            sRash_descr = sRash_descr & ""
                        Else
                            sRash_descr = sRash_descr & "身體 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("rash_descr").ToString.Trim = "" Then
                            sRash_descr = sRash_descr & ""
                        Else
                            sRash_descr = sRash_descr & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("rash_descr").ToString.Trim & " / "
                        End If
                        '寶寶感染紀錄
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("url_flag") = 0 Then
                            sInfect_descr = sInfect_descr & ""
                        Else
                            sInfect_descr = sInfect_descr & "上呼吸道感染 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("uti_flag") = 0 Then
                            sInfect_descr = sInfect_descr & ""
                        Else
                            sInfect_descr = sInfect_descr & "泌尿道感染 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("ot_flag") = 0 Then
                            sInfect_descr = sInfect_descr & ""
                        Else
                            sInfect_descr = sInfect_descr & "鵝口瘡 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("nc_flag") = 0 Then
                            sInfect_descr = sInfect_descr & ""
                        Else
                            sInfect_descr = sInfect_descr & "新生兒結膜炎 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("enteroviruses_flag") = 0 Then
                            sInfect_descr = sInfect_descr & ""
                        Else
                            sInfect_descr = sInfect_descr & "腸病毒 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("modr_flag") = 0 Then
                            sModr_descr = sModr_descr & ""
                        Else
                            sModr_descr = sModr_descr & "紅臀 / "
                            sModr_descr = sModr_descr & "範圍 : " & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("buttock_modr_a") & " x " & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("buttock_modr_b") & " / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("in_flag") = 0 Then
                            sInfect_descr = sInfect_descr & ""
                        Else
                            sInfect_descr = sInfect_descr & "新生兒膿皰疹 / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("infect_descr").ToString.Trim = "" Then
                            sInfect_descr = sInfect_descr & ""
                        Else
                            sInfect_descr = sInfect_descr & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("rash_descr").ToString.Trim & " / "
                        End If
                        '其他(有範圍)
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("buttock_rash_flag") = 0 Then
                            sModr_descr = sModr_descr & ""
                        Else
                            sModr_descr = sModr_descr & "肛門口紅疹 / "
                            sModr_descr = sModr_descr & "範圍 : " & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("buttock_rash_a") & " x " & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("buttock_rash_b") & " / "
                        End If
                        If adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("buttock_broken") = 0 Then
                            sModr_descr = sModr_descr & ""
                        Else
                            sModr_descr = sModr_descr & "肛門口破皮 / "
                            sModr_descr = sModr_descr & "範圍 : " & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("buttock_broken_a") & " x " & adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("buttock_broken_b") & " / "
                        End If
                        dRecord_t = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("record_t")
                        mListBabyBasic.Add(New BabyBasicListDataModel() With {
                                .baby_no = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("bm_no"),
                                .babybasic_no = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("no"),
                                .record_t = dRecord_t.ToString("yyyy-MM-dd HH:mm:ss"),
                                .weight_gm = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("weight_gm"),
                                .height_cm = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("height_cm"),
                                .head_cm = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("head_cm"),
                                .temperature = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("body_temperature"),
                                .heartbeat = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("heartbeat"),
                                .breathe = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("breathe"),
                                .breathe_type = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("breathe_type").ToString().Trim,
                                .activity_level = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("activity_level").ToString().Trim,
                                .umbilical_descr = sUmbilical_descr.ToString().Trim,
                                .skin_descr = sSkin_descr.ToString().Trim,
                                .birthmark_descr = sBirthmark_descr.ToString().Trim,
                                .rash_descr = sRash_descr.ToString().Trim,
                                .modr_descr = sModr_descr.ToString().Trim,
                                .infect_descr = sInfect_descr.ToString().Trim,
                                .take_care_descr = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(ni)("take_care_descr").ToString().Trim
                                })
                    Next
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyBasicList.returnstatus = 1
                    mBabyBasicList.returndescription = "成功"
                    mBabyBasicList.babybasiclist = mListBabyBasic
                    Call WriteLogFile(smLogFilePath, "[N_02_GetBabyBasicList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyBasicList))
                    Return JsonConvert.SerializeObject(mBabyBasicList)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyBasicList.returnstatus = 0
                    mBabyBasicList.returndescription = "查無寶寶照護紀錄"
                    Call WriteLogFile(smLogFilePath, "[N_02_GetBabyBasicList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyBasicList))
                    Return JsonConvert.SerializeObject(mBabyBasicList)
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mBabyBasicList.returnstatus = 0
                mBabyBasicList.returndescription = "開啟資料庫失敗" 'M0002
                Call WriteLogFile(smLogFilePath, "[N_02_GetBabyBasicList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyBasicList))
                Return JsonConvert.SerializeObject(mBabyBasicList)
            End If


        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[N_02_GetBabyBasicList]" & "[Exception] :" & "baby_no:" & baby_no & "start_t:" & start_t & "end_t:" & end_t & ";" & ex.Message)
            mBabyBasicList.returnstatus = 0
            mBabyBasicList.returndescription = "取得寶寶護理紀錄列表資訊異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mBabyBasicList)
        End Try
    End Function
    <WebMethod(Description:="取得寶寶護理紀錄")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function N_03_GetBabyBasicInfo(baby_no As Int32, babybasic_no As Int32) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mBabyBasicInfo As New GetGetBabyBasicInfoModel
        Dim adoConnection As New MySqlConnector.MySqlConnection

        Try
            Call WriteLogFile(smLogFilePath, "[N_03_GetBabyBasicInfo]" & "step1." & "[Input] :" & "baby_no:" & baby_no & "Babybasic_no:" & babybasic_no)
            '判斷輸入值
            If baby_no <= 0 Then
                mBabyBasicInfo.returnstatus = 0
                mBabyBasicInfo.returndescription = "寶寶編號錯誤，請設定一個寶寶編號"
                Call WriteLogFile(smLogFilePath, "[N_03_GetBabyBasicInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyBasicInfo))
                Return JsonConvert.SerializeObject(mBabyBasicInfo)
            End If
            If babybasic_no <= 0 Then
                mBabyBasicInfo.returnstatus = 0
                mBabyBasicInfo.returndescription = "寶寶護理編號錯誤，請設定一個寶寶護理編號"
                Call WriteLogFile(smLogFilePath, "[N_03_GetBabyBasicInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyBasicInfo))
                Return JsonConvert.SerializeObject(mBabyBasicInfo)
            End If

            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '取得寶寶護理紀錄
                sSql = "SELECT * FROM baby_basic_t WHERE bm_no=" & baby_no & " and no=" & babybasic_no
                Dim adoBabyBasic As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoBabyBasicDataSet As New DataSet
                Dim nBabyBasicCount As Int32
                adoBabyBasic.Fill(adoBabyBasicDataSet, "baby_basic_t")
                nBabyBasicCount = adoBabyBasicDataSet.Tables("baby_basic_t").Rows.Count
                If nBabyBasicCount > 0 Then
                    Dim dRecord_t As DateTime
                    dRecord_t = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("record_t")
                    mBabyBasicInfo.record_t = dRecord_t.ToString("yyyy-MM-dd HH:mm:ss")
                    mBabyBasicInfo.weight_gm = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("weight_gm")
                    mBabyBasicInfo.height_cm = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("height_cm")
                    mBabyBasicInfo.head_cm = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("head_cm")
                    mBabyBasicInfo.temperature = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("body_temperature")
                    mBabyBasicInfo.heartbeat = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("heartbeat")
                    mBabyBasicInfo.breathe = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("breathe")
                    mBabyBasicInfo.breathe_type = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("breathe_type").ToString().Trim
                    mBabyBasicInfo.breathe_descr = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("breathe_descr").ToString().Trim
                    mBabyBasicInfo.activity_level = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("activity_level").ToString().Trim
                    mBabyBasicInfo.activity_descr = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("activity_descr").ToString().Trim
                    mBabyBasicInfo.uc_normal = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_normal")
                    mBabyBasicInfo.uc_fall_off = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_fall_off")
                    mBabyBasicInfo.uc_hernia = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_hernia")
                    mBabyBasicInfo.uc_wet = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_wet")
                    mBabyBasicInfo.uc_secretion = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_secretion")
                    mBabyBasicInfo.uc_secretion_color = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_secretion_color").ToString().Trim
                    mBabyBasicInfo.uc_secretion_quantity = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_secretion_quantity").ToString().Trim
                    mBabyBasicInfo.uc_oozing_blood = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_oozing_blood")
                    mBabyBasicInfo.uc_ob_color = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_ob_color").ToString().Trim
                    mBabyBasicInfo.uc_ob_quantity = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_ob_quantity").ToString().Trim
                    mBabyBasicInfo.uc_swelling = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_swelling")
                    mBabyBasicInfo.uc_peculiar_smell = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_peculiar_smell")
                    mBabyBasicInfo.uc_polyp = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_polyp")
                    mBabyBasicInfo.uc_descr = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uc_descr").ToString().Trim
                    mBabyBasicInfo.skin_peeling = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("skin_peeling")
                    mBabyBasicInfo.skin_dry = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("skin_dry")
                    mBabyBasicInfo.skin_plump = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("skin_plump")
                    mBabyBasicInfo.skin_et = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("skin_et")
                    mBabyBasicInfo.skin_pustules = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("skin_pustules")
                    mBabyBasicInfo.skin_color = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("skin_color").ToString().Trim
                    mBabyBasicInfo.jaundice = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("jaundice")
                    mBabyBasicInfo.skin_descr = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("skin_descr").ToString().Trim
                    mBabyBasicInfo.acrocyanosis_flag = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("acrocyanosis_flag")
                    mBabyBasicInfo.hemangioma_flag = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("hemangioma_flag")
                    mBabyBasicInfo.vp_flag = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("vp_flag")
                    mBabyBasicInfo.cal_macules_flag = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("cal_macules_flag")
                    mBabyBasicInfo.pigmentation_flag = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("pigmentation_flag")
                    mBabyBasicInfo.birthmark = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("birthmark").ToString().Trim
                    mBabyBasicInfo.rash_face = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("rash_face")
                    mBabyBasicInfo.rash_hand = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("rash_hand")
                    mBabyBasicInfo.rash_foot = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("rash_foot")
                    mBabyBasicInfo.rash_body = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("rash_body")
                    mBabyBasicInfo.rash_descr = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("rash_descr").ToString().Trim
                    mBabyBasicInfo.modr_flag = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("modr_flag")
                    mBabyBasicInfo.buttock_modr_a = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("buttock_modr_a")
                    mBabyBasicInfo.buttock_modr_b = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("buttock_modr_b")
                    mBabyBasicInfo.buttock_rash_flag = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("buttock_rash_flag")
                    mBabyBasicInfo.buttock_rash_a = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("buttock_rash_a")
                    mBabyBasicInfo.buttock_rash_b = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("buttock_rash_b")
                    mBabyBasicInfo.buttock_broken = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("buttock_broken")
                    mBabyBasicInfo.buttock_broken_a = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("buttock_broken_a")
                    mBabyBasicInfo.buttock_broken_b = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("buttock_broken_b")
                    mBabyBasicInfo.url_flag = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("url_flag")
                    mBabyBasicInfo.uti_flag = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("uti_flag")
                    mBabyBasicInfo.ot_flag = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("ot_flag")
                    mBabyBasicInfo.nc_flag = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("nc_flag")
                    mBabyBasicInfo.enteroviruses_flag = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("enteroviruses_flag")
                    mBabyBasicInfo.in_flag = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("in_flag")
                    mBabyBasicInfo.infect_descr = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("infect_descr").ToString().Trim
                    mBabyBasicInfo.take_care_descr = adoBabyBasicDataSet.Tables("baby_basic_t").Rows(0)("take_care_descr").ToString().Trim
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyBasicInfo.returnstatus = 1
                    mBabyBasicInfo.returndescription = "成功"
                    Call WriteLogFile(smLogFilePath, "[N_03_GetBabyBasicInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyBasicInfo))
                    Return JsonConvert.SerializeObject(mBabyBasicInfo)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyBasicInfo.returnstatus = 0
                    mBabyBasicInfo.returndescription = "查無寶寶照護紀錄"
                    Call WriteLogFile(smLogFilePath, "[N_03_GetBabyBasicInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyBasicInfo))
                    Return JsonConvert.SerializeObject(mBabyBasicInfo)
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mBabyBasicInfo.returnstatus = 0
                mBabyBasicInfo.returndescription = "開啟資料庫失敗" 'M0002
                Call WriteLogFile(smLogFilePath, "[N_03_GetBabyBasicInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyBasicInfo))
                Return JsonConvert.SerializeObject(mBabyBasicInfo)
            End If


        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[N_03_GetBabyBasicInfo]" & "[Exception] :" & "baby_no:" & baby_no & "Babybasic_no:" & babybasic_no & ";" & ex.Message)
            mBabyBasicInfo.returnstatus = 0
            mBabyBasicInfo.returndescription = "取得寶寶護理紀錄資訊異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mBabyBasicInfo)
        End Try
    End Function
    <WebMethod(Description:="取得寶寶奶量紀錄列表")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function N_04_GetBabyMilkList(baby_no As Int32, start_t As String, end_t As String) As String
        Dim sSql As String 'SQL 語法
        Dim sSqlWhere As String = ""
        Dim mBabyMilkList As New GetGetBabyMilkListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection

        Try
            Call WriteLogFile(smLogFilePath, "[N_04_GetBabyMilkList]" & "step1." & "[Input] :" & "baby_no:" & baby_no & "start_t:" & start_t & "end_t:" & end_t)
            '判斷輸入值
            If baby_no <= 0 Then
                mBabyMilkList.returnstatus = 0
                mBabyMilkList.returndescription = "寶寶編號錯誤，請設定一個寶寶編號"
                Call WriteLogFile(smLogFilePath, "[N_04_GetBabyMilkList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyMilkList))
                Return JsonConvert.SerializeObject(mBabyMilkList)
            Else
                sSqlWhere = sSqlWhere & " AND bm_no=" & baby_no
            End If
            If String.IsNullOrEmpty(start_t) Then
                mBabyMilkList.returnstatus = 0
                mBabyMilkList.returndescription = "查詢起始時間錯誤，請設定一個查詢起始時間"
                Call WriteLogFile(smLogFilePath, "[N_04_GetBabyMilkList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyMilkList))
                Return JsonConvert.SerializeObject(mBabyMilkList)
            Else
                If Mid(start_t, 1, 4) <> "1911" Then
                    sSqlWhere = sSqlWhere & " AND breastmilk_start>='" & start_t.Trim & "'"
                End If
            End If
            If String.IsNullOrEmpty(end_t) Then
                mBabyMilkList.returnstatus = 0
                mBabyMilkList.returndescription = "查詢結束時間錯誤，請設定一個查詢結束時間"
                Call WriteLogFile(smLogFilePath, "[N_04_GetBabyMilkList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyMilkList))
                Return JsonConvert.SerializeObject(mBabyMilkList)
            Else
                If Mid(end_t, 1, 4) <> "1911" Then
                    sSqlWhere = sSqlWhere & " AND breastmilk_start<='" & end_t.Trim & "'"
                End If
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '取得寶寶護理紀錄
                sSql = "SELECT * FROM baby_milk_t WHERE 0=0 " & sSqlWhere & " ORDER BY breastmilk_start DESC"
                Dim adoBabyMilk As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoBabyMilkDataSet As New DataSet
                Dim nBabyMilkCount As Int32
                Dim mListBabyMilk As New List(Of BabyMilkListDataModel)
                adoBabyMilk.Fill(adoBabyMilkDataSet, "baby_milk_t")
                nBabyMilkCount = adoBabyMilkDataSet.Tables("baby_milk_t").Rows.Count
                If nBabyMilkCount > 0 Then
                    For ni = 0 To nBabyMilkCount - 1
                        Dim dRecord_t As DateTime
                        dRecord_t = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(ni)("breastmilk_start")
                        mListBabyMilk.Add(New BabyMilkListDataModel() With {
                                .baby_no = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(ni)("bm_no"),
                                .babymilk_no = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(ni)("no"),
                                .record_t = dRecord_t.ToString("yyyy-MM-dd HH:mm:ss"),
                                .feeding_setting = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(ni)("feeding_setting").ToString().Trim,
                                .milk_minutes = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(ni)("milk_minutes"),
                                .milk_brand = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(ni)("milk_brand").ToString().Trim,
                                .milk_type = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(ni)("milk_type").ToString().Trim,
                                .milk_total = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(ni)("milk_total"),
                                .milk_way = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(ni)("milk_way").ToString().Trim,
                                .overflowing = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(ni)("overflowing").ToString().Trim,
                                .spit_milk = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(ni)("spit_milk").ToString().Trim,
                                .suck_swallow = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(ni)("suck_swallow").ToString().Trim
                                })
                    Next
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyMilkList.returnstatus = 1
                    mBabyMilkList.returndescription = "成功"
                    mBabyMilkList.babymilklist = mListBabyMilk
                    Call WriteLogFile(smLogFilePath, "[N_04_GetBabyMilkList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyMilkList))
                    Return JsonConvert.SerializeObject(mBabyMilkList)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyMilkList.returnstatus = 0
                    mBabyMilkList.returndescription = "查無寶寶奶量紀錄"
                    Call WriteLogFile(smLogFilePath, "[N_04_GetBabyMilkList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyMilkList))
                    Return JsonConvert.SerializeObject(mBabyMilkList)
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mBabyMilkList.returnstatus = 0
                mBabyMilkList.returndescription = "開啟資料庫失敗" 'M0002
                Call WriteLogFile(smLogFilePath, "[N_04_GetBabyMilkList]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyMilkList))
                Return JsonConvert.SerializeObject(mBabyMilkList)
            End If


        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[N_04_GetBabyMilkList]" & "[Exception] :" & "baby_no:" & baby_no & "start_t:" & start_t & "end_t:" & end_t & ";" & ex.Message)
            mBabyMilkList.returnstatus = 0
            mBabyMilkList.returndescription = "取得寶寶奶量紀錄列表資訊異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mBabyMilkList)
        End Try
    End Function
    <WebMethod(Description:="取得寶寶奶量紀錄")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function N_05_GetBabyMilkInfo(baby_no As Int32, babymilk_no As Int32) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mBabyMilkInfo As New GetGetBabyMilkInfoModel
        Dim adoConnection As New MySqlConnector.MySqlConnection

        Try
            Call WriteLogFile(smLogFilePath, "[N_05_GetBabyMilkInfo]" & "step1." & "[Input] :" & "baby_no:" & baby_no & "babymilk_no:" & babymilk_no)
            '判斷輸入值
            If baby_no <= 0 Then
                mBabyMilkInfo.returnstatus = 0
                mBabyMilkInfo.returndescription = "寶寶編號錯誤，請設定一個寶寶編號"
                Call WriteLogFile(smLogFilePath, "[N_05_GetBabyMilkInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyMilkInfo))
                Return JsonConvert.SerializeObject(mBabyMilkInfo)
            End If
            If babymilk_no <= 0 Then
                mBabyMilkInfo.returnstatus = 0
                mBabyMilkInfo.returndescription = "寶寶奶量編號錯誤，請設定一個奶量編號"
                Call WriteLogFile(smLogFilePath, "[N_05_GetBabyMilkInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyMilkInfo))
                Return JsonConvert.SerializeObject(mBabyMilkInfo)
            End If

            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '取得奶量紀錄
                sSql = "SELECT * FROM baby_milk_t WHERE bm_no=" & baby_no & " and no=" & babymilk_no
                Dim adoBabyMilk As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoBabyMilkDataSet As New DataSet
                Dim nBabyMilkCount As Int32
                adoBabyMilk.Fill(adoBabyMilkDataSet, "baby_milk_t")
                nBabyMilkCount = adoBabyMilkDataSet.Tables("baby_milk_t").Rows.Count
                If nBabyMilkCount > 0 Then
                    Dim dRecord_t As DateTime
                    Dim breastmilk_start As DateTime
                    Dim breastmil_end As DateTime
                    dRecord_t = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(0)("breastmilk_start")
                    breastmilk_start = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(0)("breastmilk_start")
                    breastmil_end = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(0)("breastmil_end")

                    mBabyMilkInfo.record_t = dRecord_t.ToString("yyyy-MM-dd HH:mm:ss")
                    mBabyMilkInfo.feeding_setting = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(0)("feeding_setting").ToString().Trim
                    mBabyMilkInfo.milk_way = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(0)("milk_way").ToString().Trim
                    mBabyMilkInfo.milk_brand = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(0)("milk_brand").ToString().Trim
                    mBabyMilkInfo.milk_type = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(0)("milk_type").ToString().Trim
                    mBabyMilkInfo.milk_total = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(0)("milk_total")
                    mBabyMilkInfo.breastmilk_start = breastmilk_start.ToString("yyyy-MM-dd HH:mm:ss")
                    mBabyMilkInfo.breastmil_end = breastmil_end.ToString("yyyy-MM-dd HH:mm:ss")
                    mBabyMilkInfo.milk_minutes = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(0)("milk_minutes")
                    mBabyMilkInfo.overflowing = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(0)("overflowing").ToString().Trim
                    mBabyMilkInfo.spit_milk = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(0)("spit_milk").ToString().Trim
                    mBabyMilkInfo.suck_swallow = adoBabyMilkDataSet.Tables("baby_milk_t").Rows(0)("suck_swallow").ToString().Trim

                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyMilkInfo.returnstatus = 1
                    mBabyMilkInfo.returndescription = "成功"
                    Call WriteLogFile(smLogFilePath, "[N_05_GetBabyMilkInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyMilkInfo))
                    Return JsonConvert.SerializeObject(mBabyMilkInfo)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mBabyMilkInfo.returnstatus = 0
                    mBabyMilkInfo.returndescription = "查無寶寶奶量紀錄"
                    Call WriteLogFile(smLogFilePath, "[N_05_GetBabyMilkInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyMilkInfo))
                    Return JsonConvert.SerializeObject(mBabyMilkInfo)
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mBabyMilkInfo.returnstatus = 0
                mBabyMilkInfo.returndescription = "開啟資料庫失敗" 'M0002
                Call WriteLogFile(smLogFilePath, "[N_05_GetBabyMilkInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mBabyMilkInfo))
                Return JsonConvert.SerializeObject(mBabyMilkInfo)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[N_05_GetBabyMilkInfo]" & "[Exception] :" & "baby_no:" & baby_no & "babymilk_no:" & babymilk_no & ";" & ex.Message)
            mBabyMilkInfo.returnstatus = 0
            mBabyMilkInfo.returndescription = "取得寶寶奶量紀錄資訊異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mBabyMilkInfo)
        End Try
    End Function
    <WebMethod(Description:="設定寶寶護理資料明細")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function N_06_SetBabyBasicInfo(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection

        Try
            Call WriteLogFile(smLogFilePath, "[N_06_SetBabyBasicInfo]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料" 'M1015
                Call WriteLogFile(smLogFilePath, "[N_06_SetBabyBasicInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)

                '取得編輯資料
                Dim mSetBabyBasicInfo As New SetBabyBasicInfoModel
                mSetBabyBasicInfo.operatemode = objJoson("operatemode")
                mSetBabyBasicInfo.baby_no = objJoson("baby_no")
                mSetBabyBasicInfo.babybasic_no = objJoson("babybasic_no")
                mSetBabyBasicInfo.record_t = objJoson("record_t")
                mSetBabyBasicInfo.weight_gm = objJoson("weight_gm")
                mSetBabyBasicInfo.height_cm = objJoson("height_cm")
                mSetBabyBasicInfo.head_cm = objJoson("head_cm")
                mSetBabyBasicInfo.temperature = objJoson("temperature")
                mSetBabyBasicInfo.heartbeat = objJoson("heartbeat")
                mSetBabyBasicInfo.breathe = objJoson("breathe")
                mSetBabyBasicInfo.breathe_type = objJoson("breathe_type")
                mSetBabyBasicInfo.breathe_descr = objJoson("breathe_descr")
                mSetBabyBasicInfo.activity_level = objJoson("activity_level")
                mSetBabyBasicInfo.activity_descr = objJoson("activity_descr")
                mSetBabyBasicInfo.uc_normal = objJoson("uc_normal")
                mSetBabyBasicInfo.uc_fall_off = objJoson("uc_fall_off")
                mSetBabyBasicInfo.uc_hernia = objJoson("uc_hernia")
                mSetBabyBasicInfo.uc_wet = objJoson("uc_wet")
                mSetBabyBasicInfo.uc_secretion = objJoson("uc_secretion")
                mSetBabyBasicInfo.uc_secretion_color = objJoson("uc_secretion_color")
                mSetBabyBasicInfo.uc_secretion_quantity = objJoson("uc_secretion_quantity")
                mSetBabyBasicInfo.uc_oozing_blood = objJoson("uc_oozing_blood")
                mSetBabyBasicInfo.uc_ob_color = objJoson("uc_ob_color")
                mSetBabyBasicInfo.uc_ob_quantity = objJoson("uc_ob_quantity")
                mSetBabyBasicInfo.uc_swelling = objJoson("uc_swelling")
                mSetBabyBasicInfo.uc_peculiar_smell = objJoson("uc_peculiar_smell")
                mSetBabyBasicInfo.uc_polyp = objJoson("uc_polyp")
                mSetBabyBasicInfo.uc_descr = objJoson("uc_descr")
                mSetBabyBasicInfo.skin_peeling = objJoson("skin_peeling")
                mSetBabyBasicInfo.skin_dry = objJoson("skin_dry")
                mSetBabyBasicInfo.skin_plump = objJoson("skin_plump")
                mSetBabyBasicInfo.skin_et = objJoson("skin_et")
                mSetBabyBasicInfo.skin_pustules = objJoson("skin_pustules")
                mSetBabyBasicInfo.skin_color = objJoson("skin_color")
                mSetBabyBasicInfo.jaundice = objJoson("jaundice")
                mSetBabyBasicInfo.skin_descr = objJoson("skin_descr")
                mSetBabyBasicInfo.acrocyanosis_flag = objJoson("acrocyanosis_flag")
                mSetBabyBasicInfo.hemangioma_flag = objJoson("hemangioma_flag")
                mSetBabyBasicInfo.vp_flag = objJoson("vp_flag")
                mSetBabyBasicInfo.cal_macules_flag = objJoson("cal_macules_flag")
                mSetBabyBasicInfo.pigmentation_flag = objJoson("pigmentation_flag")
                mSetBabyBasicInfo.birthmark = objJoson("birthmark")
                mSetBabyBasicInfo.rash_face = objJoson("rash_face")
                mSetBabyBasicInfo.rash_hand = objJoson("rash_hand")
                mSetBabyBasicInfo.rash_foot = objJoson("rash_foot")
                mSetBabyBasicInfo.rash_body = objJoson("rash_body")
                mSetBabyBasicInfo.rash_descr = objJoson("rash_descr")
                mSetBabyBasicInfo.modr_flag = objJoson("modr_flag")
                mSetBabyBasicInfo.buttock_modr_a = objJoson("buttock_modr_a")
                mSetBabyBasicInfo.buttock_modr_b = objJoson("buttock_modr_b")
                mSetBabyBasicInfo.buttock_rash_flag = objJoson("buttock_rash_flag")
                mSetBabyBasicInfo.buttock_rash_a = objJoson("buttock_rash_a")
                mSetBabyBasicInfo.buttock_rash_b = objJoson("buttock_rash_b")
                mSetBabyBasicInfo.buttock_broken = objJoson("buttock_broken")
                mSetBabyBasicInfo.buttock_broken_a = objJoson("buttock_broken_a")
                mSetBabyBasicInfo.buttock_broken_b = objJoson("buttock_broken_b")
                mSetBabyBasicInfo.url_flag = objJoson("url_flag")
                mSetBabyBasicInfo.uti_flag = objJoson("uti_flag")
                mSetBabyBasicInfo.ot_flag = objJoson("ot_flag")
                mSetBabyBasicInfo.nc_flag = objJoson("nc_flag")
                mSetBabyBasicInfo.enteroviruses_flag = objJoson("enteroviruses_flag")
                mSetBabyBasicInfo.in_flag = objJoson("in_flag")
                mSetBabyBasicInfo.infect_descr = objJoson("infect_descr")
                mSetBabyBasicInfo.take_care_descr = objJoson("take_care_descr")

                '欄位判斷
                If mSetBabyBasicInfo.operatemode.Trim <> "C" And mSetBabyBasicInfo.operatemode.Trim <> "U" And mSetBabyBasicInfo.operatemode.Trim <> "D" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式" 'M1017
                    Call WriteLogFile(smLogFilePath, "[N_06_SetBabyBasicInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If mSetBabyBasicInfo.baby_no < 0 Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "寶寶編號錯誤，請輸入正確的寶寶編號"
                    Call WriteLogFile(smLogFilePath, "[N_06_SetBabyBasicInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If mSetBabyBasicInfo.babybasic_no < 0 Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "寶寶護理編號錯誤，請輸入正確的寶寶護理編號"
                    Call WriteLogFile(smLogFilePath, "[N_06_SetBabyBasicInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If IsDate(mSetBabyBasicInfo.record_t) = False Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "寶寶護理時間錯誤，請輸入正確的寶寶護理時間"
                    Call WriteLogFile(smLogFilePath, "[N_06_SetBabyBasicInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If


                '編輯資料
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim sSql As String = ""
                    If mSetBabyBasicInfo.operatemode = "C" Then
                        sSql = "SELECT * FROM baby_basic_t WHERE no=0"
                    ElseIf mSetBabyBasicInfo.operatemode = "U" Or mSetBabyBasicInfo.operatemode = "D" Then
                        sSql = "SELECT * FROM baby_basic_t WHERE bm_no =" & mSetBabyBasicInfo.baby_no & " AND no=" & mSetBabyBasicInfo.babybasic_no
                    End If

                    Dim adoDaBabyBasic As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsBabyBasic As New DataSet
                    Dim adoDataRowBabyBasic As DataRow
                    Dim adoCbBabyBasic As New MySqlConnector.MySqlCommandBuilder(adoDaBabyBasic)
                    adoDaBabyBasic.Fill(adoDsBabyBasic, "baby_basic_t")
                    Dim nBabyBasicCnt As Long = adoDsBabyBasic.Tables("baby_basic_t").Rows.Count
                    If mSetBabyBasicInfo.operatemode = "U" Or mSetBabyBasicInfo.operatemode = "D" Then
                        If nBabyBasicCnt = 0 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "查無寶寶護理資料，請重新編輯"
                            Call WriteLogFile(smLogFilePath, "[N_06_SetBabyBasicInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    End If
                    If mSetBabyBasicInfo.operatemode = "C" Then
                        '新增資料
                        adoDaBabyBasic.InsertCommand = adoCbBabyBasic.GetInsertCommand()
                        adoDataRowBabyBasic = adoDsBabyBasic.Tables("baby_basic_t").NewRow
                        adoDataRowBabyBasic("bm_no") = mSetBabyBasicInfo.baby_no
                        adoDataRowBabyBasic("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowBabyBasic("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowBabyBasic("del_t") = "1911-01-01 00:00:00"
                        adoDataRowBabyBasic("record_t") = mSetBabyBasicInfo.record_t
                        'adoDataRowBabyBasic("record_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowBabyBasic("record_status") = "Y"
                        adoDataRowBabyBasic("weight_gm") = mSetBabyBasicInfo.weight_gm
                        adoDataRowBabyBasic("height_cm") = mSetBabyBasicInfo.height_cm
                        adoDataRowBabyBasic("head_cm") = mSetBabyBasicInfo.head_cm
                        adoDataRowBabyBasic("body_temperature") = mSetBabyBasicInfo.temperature
                        adoDataRowBabyBasic("heartbeat") = mSetBabyBasicInfo.heartbeat
                        adoDataRowBabyBasic("breathe") = mSetBabyBasicInfo.breathe
                        adoDataRowBabyBasic("breathe_type") = mSetBabyBasicInfo.breathe_type
                        adoDataRowBabyBasic("breathe_descr") = mSetBabyBasicInfo.breathe_descr
                        adoDataRowBabyBasic("activity_level") = mSetBabyBasicInfo.activity_level
                        adoDataRowBabyBasic("activity_descr") = mSetBabyBasicInfo.activity_descr
                        adoDataRowBabyBasic("uc_normal") = mSetBabyBasicInfo.uc_normal
                        adoDataRowBabyBasic("uc_fall_off") = mSetBabyBasicInfo.uc_fall_off
                        adoDataRowBabyBasic("uc_hernia") = mSetBabyBasicInfo.uc_hernia
                        adoDataRowBabyBasic("uc_wet") = mSetBabyBasicInfo.uc_wet
                        adoDataRowBabyBasic("uc_secretion") = mSetBabyBasicInfo.uc_secretion
                        adoDataRowBabyBasic("uc_secretion_color") = mSetBabyBasicInfo.uc_secretion_color
                        adoDataRowBabyBasic("uc_secretion_quantity") = mSetBabyBasicInfo.uc_secretion_quantity
                        adoDataRowBabyBasic("uc_oozing_blood") = mSetBabyBasicInfo.uc_oozing_blood
                        adoDataRowBabyBasic("uc_ob_color") = mSetBabyBasicInfo.uc_ob_color
                        adoDataRowBabyBasic("uc_ob_quantity") = mSetBabyBasicInfo.uc_ob_quantity
                        adoDataRowBabyBasic("uc_swelling") = mSetBabyBasicInfo.uc_swelling
                        adoDataRowBabyBasic("uc_peculiar_smell") = mSetBabyBasicInfo.uc_peculiar_smell
                        adoDataRowBabyBasic("uc_polyp") = mSetBabyBasicInfo.uc_polyp
                        adoDataRowBabyBasic("uc_descr") = mSetBabyBasicInfo.uc_descr
                        adoDataRowBabyBasic("skin_peeling") = mSetBabyBasicInfo.skin_peeling
                        adoDataRowBabyBasic("skin_dry") = mSetBabyBasicInfo.skin_dry
                        adoDataRowBabyBasic("skin_plump") = mSetBabyBasicInfo.skin_plump
                        adoDataRowBabyBasic("skin_et") = mSetBabyBasicInfo.skin_et
                        adoDataRowBabyBasic("skin_pustules") = mSetBabyBasicInfo.skin_pustules
                        adoDataRowBabyBasic("skin_color") = mSetBabyBasicInfo.skin_color
                        adoDataRowBabyBasic("jaundice") = mSetBabyBasicInfo.jaundice
                        adoDataRowBabyBasic("skin_descr") = mSetBabyBasicInfo.skin_descr
                        adoDataRowBabyBasic("acrocyanosis_flag") = mSetBabyBasicInfo.acrocyanosis_flag
                        adoDataRowBabyBasic("hemangioma_flag") = mSetBabyBasicInfo.hemangioma_flag
                        adoDataRowBabyBasic("vp_flag") = mSetBabyBasicInfo.vp_flag
                        adoDataRowBabyBasic("cal_macules_flag") = mSetBabyBasicInfo.cal_macules_flag
                        adoDataRowBabyBasic("pigmentation_flag") = mSetBabyBasicInfo.pigmentation_flag
                        adoDataRowBabyBasic("birthmark") = mSetBabyBasicInfo.birthmark
                        adoDataRowBabyBasic("rash_face") = mSetBabyBasicInfo.rash_face
                        adoDataRowBabyBasic("rash_hand") = mSetBabyBasicInfo.rash_hand
                        adoDataRowBabyBasic("rash_foot") = mSetBabyBasicInfo.rash_foot
                        adoDataRowBabyBasic("rash_body") = mSetBabyBasicInfo.rash_body
                        adoDataRowBabyBasic("rash_descr") = mSetBabyBasicInfo.rash_descr
                        adoDataRowBabyBasic("modr_flag") = mSetBabyBasicInfo.modr_flag
                        adoDataRowBabyBasic("buttock_modr_a") = mSetBabyBasicInfo.buttock_modr_a
                        adoDataRowBabyBasic("buttock_modr_b") = mSetBabyBasicInfo.buttock_modr_b
                        adoDataRowBabyBasic("buttock_rash_flag") = mSetBabyBasicInfo.buttock_rash_flag
                        adoDataRowBabyBasic("buttock_rash_a") = mSetBabyBasicInfo.buttock_rash_a
                        adoDataRowBabyBasic("buttock_rash_b") = mSetBabyBasicInfo.buttock_rash_b
                        adoDataRowBabyBasic("buttock_broken") = mSetBabyBasicInfo.buttock_broken
                        adoDataRowBabyBasic("buttock_broken_a") = mSetBabyBasicInfo.buttock_broken_a
                        adoDataRowBabyBasic("buttock_broken_b") = mSetBabyBasicInfo.buttock_broken_b
                        adoDataRowBabyBasic("url_flag") = mSetBabyBasicInfo.url_flag
                        adoDataRowBabyBasic("uti_flag") = mSetBabyBasicInfo.uti_flag
                        adoDataRowBabyBasic("ot_flag") = mSetBabyBasicInfo.ot_flag
                        adoDataRowBabyBasic("nc_flag") = mSetBabyBasicInfo.nc_flag
                        adoDataRowBabyBasic("enteroviruses_flag") = mSetBabyBasicInfo.enteroviruses_flag
                        adoDataRowBabyBasic("in_flag") = mSetBabyBasicInfo.in_flag
                        adoDataRowBabyBasic("infect_descr") = mSetBabyBasicInfo.infect_descr
                        adoDataRowBabyBasic("take_care_descr") = mSetBabyBasicInfo.take_care_descr
                        adoDsBabyBasic.Tables("baby_basic_t").Rows.Add(adoDataRowBabyBasic)
                        adoDaBabyBasic.Update(adoDsBabyBasic.Tables("baby_basic_t"))
                        adoDsBabyBasic.Tables("baby_basic_t").AcceptChanges()
                    ElseIf mSetBabyBasicInfo.operatemode = "U" Then
                        '更新資料
                        adoDaBabyBasic.UpdateCommand = adoCbBabyBasic.GetUpdateCommand
                        adoDataRowBabyBasic = adoDsBabyBasic.Tables("baby_basic_t").Rows(0)
                        adoDataRowBabyBasic("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowBabyBasic("del_t") = "1911-01-01 00:00:00"
                        adoDataRowBabyBasic("record_t") = mSetBabyBasicInfo.record_t
                        adoDataRowBabyBasic("weight_gm") = mSetBabyBasicInfo.weight_gm
                        adoDataRowBabyBasic("height_cm") = mSetBabyBasicInfo.height_cm
                        adoDataRowBabyBasic("head_cm") = mSetBabyBasicInfo.head_cm
                        adoDataRowBabyBasic("body_temperature") = mSetBabyBasicInfo.temperature
                        adoDataRowBabyBasic("heartbeat") = mSetBabyBasicInfo.heartbeat
                        adoDataRowBabyBasic("breathe") = mSetBabyBasicInfo.breathe
                        adoDataRowBabyBasic("breathe_type") = mSetBabyBasicInfo.breathe_type
                        adoDataRowBabyBasic("breathe_descr") = mSetBabyBasicInfo.breathe_descr
                        adoDataRowBabyBasic("activity_level") = mSetBabyBasicInfo.activity_level
                        adoDataRowBabyBasic("activity_descr") = mSetBabyBasicInfo.activity_descr
                        adoDataRowBabyBasic("uc_normal") = mSetBabyBasicInfo.uc_normal
                        adoDataRowBabyBasic("uc_fall_off") = mSetBabyBasicInfo.uc_fall_off
                        adoDataRowBabyBasic("uc_hernia") = mSetBabyBasicInfo.uc_hernia
                        adoDataRowBabyBasic("uc_wet") = mSetBabyBasicInfo.uc_wet
                        adoDataRowBabyBasic("uc_secretion") = mSetBabyBasicInfo.uc_secretion
                        adoDataRowBabyBasic("uc_secretion_color") = mSetBabyBasicInfo.uc_secretion_color
                        adoDataRowBabyBasic("uc_secretion_quantity") = mSetBabyBasicInfo.uc_secretion_quantity
                        adoDataRowBabyBasic("uc_oozing_blood") = mSetBabyBasicInfo.uc_oozing_blood
                        adoDataRowBabyBasic("uc_ob_color") = mSetBabyBasicInfo.uc_ob_color
                        adoDataRowBabyBasic("uc_ob_quantity") = mSetBabyBasicInfo.uc_ob_quantity
                        adoDataRowBabyBasic("uc_swelling") = mSetBabyBasicInfo.uc_swelling
                        adoDataRowBabyBasic("uc_peculiar_smell") = mSetBabyBasicInfo.uc_peculiar_smell
                        adoDataRowBabyBasic("uc_polyp") = mSetBabyBasicInfo.uc_polyp
                        adoDataRowBabyBasic("uc_descr") = mSetBabyBasicInfo.uc_descr
                        adoDataRowBabyBasic("skin_peeling") = mSetBabyBasicInfo.skin_peeling
                        adoDataRowBabyBasic("skin_dry") = mSetBabyBasicInfo.skin_dry
                        adoDataRowBabyBasic("skin_plump") = mSetBabyBasicInfo.skin_plump
                        adoDataRowBabyBasic("skin_et") = mSetBabyBasicInfo.skin_et
                        adoDataRowBabyBasic("skin_pustules") = mSetBabyBasicInfo.skin_pustules
                        adoDataRowBabyBasic("skin_color") = mSetBabyBasicInfo.skin_color
                        adoDataRowBabyBasic("jaundice") = mSetBabyBasicInfo.jaundice
                        adoDataRowBabyBasic("skin_descr") = mSetBabyBasicInfo.skin_descr
                        adoDataRowBabyBasic("acrocyanosis_flag") = mSetBabyBasicInfo.acrocyanosis_flag
                        adoDataRowBabyBasic("hemangioma_flag") = mSetBabyBasicInfo.hemangioma_flag
                        adoDataRowBabyBasic("vp_flag") = mSetBabyBasicInfo.vp_flag
                        adoDataRowBabyBasic("cal_macules_flag") = mSetBabyBasicInfo.cal_macules_flag
                        adoDataRowBabyBasic("pigmentation_flag") = mSetBabyBasicInfo.pigmentation_flag
                        adoDataRowBabyBasic("birthmark") = mSetBabyBasicInfo.birthmark
                        adoDataRowBabyBasic("rash_face") = mSetBabyBasicInfo.rash_face
                        adoDataRowBabyBasic("rash_hand") = mSetBabyBasicInfo.rash_hand
                        adoDataRowBabyBasic("rash_foot") = mSetBabyBasicInfo.rash_foot
                        adoDataRowBabyBasic("rash_body") = mSetBabyBasicInfo.rash_body
                        adoDataRowBabyBasic("rash_descr") = mSetBabyBasicInfo.rash_descr
                        adoDataRowBabyBasic("modr_flag") = mSetBabyBasicInfo.modr_flag
                        adoDataRowBabyBasic("buttock_modr_a") = mSetBabyBasicInfo.buttock_modr_a
                        adoDataRowBabyBasic("buttock_modr_b") = mSetBabyBasicInfo.buttock_modr_b
                        adoDataRowBabyBasic("buttock_rash_flag") = mSetBabyBasicInfo.buttock_rash_flag
                        adoDataRowBabyBasic("buttock_rash_a") = mSetBabyBasicInfo.buttock_rash_a
                        adoDataRowBabyBasic("buttock_rash_b") = mSetBabyBasicInfo.buttock_rash_b
                        adoDataRowBabyBasic("buttock_broken") = mSetBabyBasicInfo.buttock_broken
                        adoDataRowBabyBasic("buttock_broken_a") = mSetBabyBasicInfo.buttock_broken_a
                        adoDataRowBabyBasic("buttock_broken_b") = mSetBabyBasicInfo.buttock_broken_b
                        adoDataRowBabyBasic("url_flag") = mSetBabyBasicInfo.url_flag
                        adoDataRowBabyBasic("uti_flag") = mSetBabyBasicInfo.uti_flag
                        adoDataRowBabyBasic("ot_flag") = mSetBabyBasicInfo.ot_flag
                        adoDataRowBabyBasic("nc_flag") = mSetBabyBasicInfo.nc_flag
                        adoDataRowBabyBasic("enteroviruses_flag") = mSetBabyBasicInfo.enteroviruses_flag
                        adoDataRowBabyBasic("in_flag") = mSetBabyBasicInfo.in_flag
                        adoDataRowBabyBasic("infect_descr") = mSetBabyBasicInfo.infect_descr
                        adoDataRowBabyBasic("take_care_descr") = mSetBabyBasicInfo.take_care_descr
                        adoDaBabyBasic.Update(adoDsBabyBasic.Tables("baby_basic_t"))
                        adoDsBabyBasic.Tables("baby_basic_t").AcceptChanges()
                    ElseIf mSetBabyBasicInfo.operatemode = "D" Then
                        '刪除資料
                        adoDaBabyBasic.UpdateCommand = adoCbBabyBasic.GetUpdateCommand
                        adoDataRowBabyBasic = adoDsBabyBasic.Tables("baby_basic_t").Rows(0)
                        adoDataRowBabyBasic("del_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDaBabyBasic.Update(adoDsBabyBasic.Tables("baby_basic_t"))
                        adoDsBabyBasic.Tables("baby_basic_t").AcceptChanges()
                    End If
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If mSetBabyBasicInfo.operatemode = "C" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料新增完成"
                    ElseIf mSetBabyBasicInfo.operatemode = "U" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料更新完成"
                    Else
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料刪除完成"
                    End If
                    Call WriteLogFile(smLogFilePath, "[N_06_SetBabyBasicInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗" 'M0002
                    Call WriteLogFile(smLogFilePath, "[N_06_SetBabyBasicInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[N_06_SetBabyBasicInfo]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            mReturn.returndescription = "設定寶寶護理資料異常 : 請聯絡維護工程師" 'M0004
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="設定寶寶奶量資料明細")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function N_07_SetBabyMilkInfo(sJsonString As String) As String
        Dim mReturn As New GetReturnSatusModel
        Dim adoConnection As New MySqlConnector.MySqlConnection

        Try
            Call WriteLogFile(smLogFilePath, "[N_07_SetBabyMilkInfo]" & "step1." & "[Input] :" & sJsonString)
            '判斷是否有輸入資料
            If String.IsNullOrEmpty(sJsonString) Then
                mReturn.returnstatus = 0
                mReturn.returndescription = "編輯資料錯誤，請輸入編輯資料" 'M1015
                Call WriteLogFile(smLogFilePath, "[N_07_SetBabyMilkInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                Return JsonConvert.SerializeObject(mReturn)
            Else
                '進行JSON 字串解析
                Dim objJoson As JObject
                objJoson = JsonConvert.DeserializeObject(Of JObject)(sJsonString)

                '取得編輯資料
                Dim mSetBabyMilkInfo As New SetBabyMilkInfoModel
                mSetBabyMilkInfo.operatemode = objJoson("operatemode")
                mSetBabyMilkInfo.baby_no = objJoson("baby_no")
                mSetBabyMilkInfo.babymilk_no = objJoson("babymilk_no")
                mSetBabyMilkInfo.feeding_setting = objJoson("feeding_setting")
                mSetBabyMilkInfo.milk_way = objJoson("milk_way")
                mSetBabyMilkInfo.milk_brand = objJoson("milk_brand")
                mSetBabyMilkInfo.milk_type = objJoson("milk_type")
                mSetBabyMilkInfo.milk_total = objJoson("milk_total")
                mSetBabyMilkInfo.breastmilk_start = objJoson("breastmilk_start")
                mSetBabyMilkInfo.breastmil_end = objJoson("breastmil_end")
                mSetBabyMilkInfo.milk_minutes = objJoson("milk_minutes")
                mSetBabyMilkInfo.overflowing = objJoson("overflowing")
                mSetBabyMilkInfo.spit_milk = objJoson("spit_milk")
                mSetBabyMilkInfo.suck_swallow = objJoson("suck_swallow")

                '欄位判斷
                If mSetBabyMilkInfo.operatemode.Trim <> "C" And mSetBabyMilkInfo.operatemode.Trim <> "U" And mSetBabyMilkInfo.operatemode.Trim <> "D" Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "編輯模式錯誤，請輸入正確的編輯模式" 'M1017
                    Call WriteLogFile(smLogFilePath, "[N_07_SetBabyMilkInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If mSetBabyMilkInfo.baby_no < 0 Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "寶寶編號錯誤，請輸入正確的寶寶編號"
                    Call WriteLogFile(smLogFilePath, "[N_07_SetBabyMilkInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If mSetBabyMilkInfo.babymilk_no < 0 Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "寶寶奶量編號錯誤，請輸入正確的寶寶奶量編號"
                    Call WriteLogFile(smLogFilePath, "[N_07_SetBabyMilkInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If
                If IsDate(mSetBabyMilkInfo.breastmilk_start) = False Then
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "親餵(喝奶)時間錯誤，請輸入正確的親餵(喝奶)時間"
                    Call WriteLogFile(smLogFilePath, "[N_07_SetBabyMilkInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If


                '編輯資料
                adoConnection.ConnectionString = DbConString(smDbIP)
                adoConnection.Open()
                If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                    Dim sSql As String = ""
                    If mSetBabyMilkInfo.operatemode = "C" Then
                        sSql = "SELECT * FROM baby_milk_t WHERE no=0"
                    ElseIf mSetBabyMilkInfo.operatemode = "U" Or mSetBabyMilkInfo.operatemode = "D" Then
                        sSql = "SELECT * FROM baby_milk_t WHERE bm_no =" & mSetBabyMilkInfo.baby_no & " AND no=" & mSetBabyMilkInfo.babymilk_no
                    End If

                    Dim adoDaBabyMilk As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoDsBabyMilk As New DataSet
                    Dim adoDataRowBabyMilk As DataRow
                    Dim adoCbBabyMilk As New MySqlConnector.MySqlCommandBuilder(adoDaBabyMilk)
                    adoDaBabyMilk.Fill(adoDsBabyMilk, "baby_milk_t")
                    Dim nBabyMilkCnt As Long = adoDsBabyMilk.Tables("baby_milk_t").Rows.Count
                    If mSetBabyMilkInfo.operatemode = "U" Or mSetBabyMilkInfo.operatemode = "D" Then
                        If nBabyMilkCnt = 0 Then
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            mReturn.returnstatus = 0
                            mReturn.returndescription = "查無寶寶奶量資料，請重新編輯"
                            Call WriteLogFile(smLogFilePath, "[N_07_SetBabyMilkInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                            Return JsonConvert.SerializeObject(mReturn)
                        End If
                    End If
                    If mSetBabyMilkInfo.operatemode = "C" Then
                        adoDaBabyMilk.InsertCommand = adoCbBabyMilk.GetInsertCommand()
                        adoDataRowBabyMilk = adoDsBabyMilk.Tables("baby_milk_t").NewRow
                        adoDataRowBabyMilk("bm_no") = mSetBabyMilkInfo.baby_no
                        adoDataRowBabyMilk("created_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowBabyMilk("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowBabyMilk("del_t") = "1911-01-01 00:00:00"
                        adoDataRowBabyMilk("feeding_setting") = mSetBabyMilkInfo.feeding_setting
                        adoDataRowBabyMilk("milk_way") = mSetBabyMilkInfo.milk_way
                        adoDataRowBabyMilk("milk_brand") = mSetBabyMilkInfo.milk_brand
                        adoDataRowBabyMilk("milk_type") = mSetBabyMilkInfo.milk_type
                        adoDataRowBabyMilk("milk_total") = mSetBabyMilkInfo.milk_total
                        adoDataRowBabyMilk("breastmilk_start") = mSetBabyMilkInfo.breastmilk_start
                        adoDataRowBabyMilk("breastmil_end") = mSetBabyMilkInfo.breastmil_end
                        adoDataRowBabyMilk("milk_minutes") = mSetBabyMilkInfo.milk_minutes
                        'If mSetBabyMilkInfo.breastmil_end.ToString().Trim <> "" Then
                        '    adoDataRowBabyMilk("milk_minutes") = 30
                        'Else
                        '    adoDataRowBabyMilk("milk_minutes") = 0
                        'End If
                        adoDataRowBabyMilk("overflowing") = mSetBabyMilkInfo.overflowing
                        adoDataRowBabyMilk("spit_milk") = mSetBabyMilkInfo.spit_milk
                        adoDataRowBabyMilk("suck_swallow") = mSetBabyMilkInfo.suck_swallow
                        adoDsBabyMilk.Tables("baby_milk_t").Rows.Add(adoDataRowBabyMilk)
                        adoDaBabyMilk.Update(adoDsBabyMilk.Tables("baby_milk_t"))
                        adoDsBabyMilk.Tables("baby_milk_t").AcceptChanges()
                    ElseIf mSetBabyMilkInfo.operatemode = "U" Then
                        adoDaBabyMilk.UpdateCommand = adoCbBabyMilk.GetUpdateCommand
                        adoDataRowBabyMilk = adoDsBabyMilk.Tables("baby_milk_t").Rows(0)
                        adoDataRowBabyMilk("mod_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDataRowBabyMilk("del_t") = "1911-01-01 00:00:00"
                        adoDataRowBabyMilk("feeding_setting") = mSetBabyMilkInfo.feeding_setting
                        adoDataRowBabyMilk("milk_way") = mSetBabyMilkInfo.milk_way
                        adoDataRowBabyMilk("milk_brand") = mSetBabyMilkInfo.milk_brand
                        adoDataRowBabyMilk("milk_type") = mSetBabyMilkInfo.milk_type
                        adoDataRowBabyMilk("milk_total") = mSetBabyMilkInfo.milk_total
                        adoDataRowBabyMilk("breastmilk_start") = mSetBabyMilkInfo.breastmilk_start
                        adoDataRowBabyMilk("breastmil_end") = mSetBabyMilkInfo.breastmil_end
                        adoDataRowBabyMilk("milk_minutes") = mSetBabyMilkInfo.milk_minutes
                        'If mSetBabyMilkInfo.breastmil_end.ToString().Trim <> "" Then
                        '    adoDataRowBabyMilk("milk_minutes") = 30
                        'Else
                        '    adoDataRowBabyMilk("milk_minutes") = 0
                        'End If
                        adoDataRowBabyMilk("overflowing") = mSetBabyMilkInfo.overflowing
                        adoDataRowBabyMilk("spit_milk") = mSetBabyMilkInfo.spit_milk
                        adoDataRowBabyMilk("suck_swallow") = mSetBabyMilkInfo.suck_swallow
                        adoDaBabyMilk.Update(adoDsBabyMilk.Tables("baby_milk_t"))
                        adoDsBabyMilk.Tables("baby_milk_t").AcceptChanges()
                    ElseIf mSetBabyMilkInfo.operatemode = "D" Then
                        adoDaBabyMilk.UpdateCommand = adoCbBabyMilk.GetUpdateCommand
                        adoDataRowBabyMilk = adoDsBabyMilk.Tables("baby_basic_t").Rows(0)
                        adoDataRowBabyMilk("del_t") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                        adoDaBabyMilk.Update(adoDsBabyMilk.Tables("baby_milk_t"))
                        adoDsBabyMilk.Tables("baby_milk_t").AcceptChanges()
                    End If
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    If mSetBabyMilkInfo.operatemode = "C" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料新增完成"
                    ElseIf mSetBabyMilkInfo.operatemode = "U" Then
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料更新完成"
                    Else
                        mReturn.returnstatus = 1
                        mReturn.returndescription = "資料刪除完成"
                    End If
                    Call WriteLogFile(smLogFilePath, "[N_07_SetBabyMilkInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    mReturn.returnstatus = 0
                    mReturn.returndescription = "資料庫開啟失敗" 'M0002
                    Call WriteLogFile(smLogFilePath, "[N_07_SetBabyMilkInfo]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mReturn))
                    Return JsonConvert.SerializeObject(mReturn)
                End If

            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[N_07_SetBabyMilkInfo]" & "[Exception] :" & sJsonString & ";" & ex.Message)
            mReturn.returnstatus = 0
            mReturn.returndescription = "設定寶寶奶量異常 : 請聯絡維護工程師" 'M0004
            Return JsonConvert.SerializeObject(mReturn)
        End Try
    End Function
    <WebMethod(Description:="取得媽媽資訊")>
    <ScriptMethod(ResponseFormat:=ResponseFormat.Json)>
    Public Function N_11_GetMama(mama_no As Int32) As String
        '變數宣告
        Dim sSql As String 'SQL 語法
        Dim mMamaBabyList As New GetMamaBabyListModel
        Dim adoConnection As New MySqlConnector.MySqlConnection

        Try
            Call WriteLogFile(smLogFilePath, "[N_11_GetMama]" & "step1." & "[Input] :" & "mama_no:" & mama_no)
            '判斷輸入值
            If String.IsNullOrEmpty(mama_no) Then
                mMamaBabyList.returnstatus = 0
                mMamaBabyList.returndescription = "媽媽編號錯誤"
                Call WriteLogFile(smLogFilePath, "[N_11_GetMama]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mMamaBabyList))
                Return JsonConvert.SerializeObject(mMamaBabyList)
            End If
            If mama_no < 0 Then
                mMamaBabyList.returnstatus = 0
                mMamaBabyList.returndescription = "媽媽編號錯誤" 'M1026
                Call WriteLogFile(smLogFilePath, "[N_11_GetMama]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mMamaBabyList))
                Return JsonConvert.SerializeObject(mMamaBabyList)
            End If
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                '取得入住者(媽媽)資訊
                sSql = "SELECT * FROM customer_mama_t WHERE no=" & mama_no
                Dim adoCustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoCustomerDataSet As New DataSet
                Dim nCustomerCount As Int32
                adoCustomer.Fill(adoCustomerDataSet, "customer_mama_t")
                nCustomerCount = adoCustomerDataSet.Tables("customer_mama_t").Rows.Count
                Dim mListMamaBaby As New List(Of MamaBabyListDataModel)
                If nCustomerCount > 0 Then
                    Dim mMamaRoom As New room_list_t
                    Call GetRoom(adoConnection, mama_no, mMamaRoom)
                    '取得寶寶主要檔案資訊(baby_main_t)
                    sSql = "SELECT * FROM baby_main_t WHERE mm_no=" & mama_no
                    Dim nBabyMainCount As Int32 = 0
                    Dim adoBabyMain As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                    Dim adoBabyMainDataSet As New DataSet
                    adoBabyMain.Fill(adoBabyMainDataSet, "baby_main_t")
                    nBabyMainCount = adoBabyMainDataSet.Tables("baby_main_t").Rows.Count
                    If nBabyMainCount > 0 Then
                        For nk = 0 To nBabyMainCount - 1
                            Dim sGender As String = "M"
                            Dim sBabyName As String = ""
                            sGender = adoBabyMainDataSet.Tables("baby_main_t").Rows(nk)("gender")
                            If sGender = "F" Then
                                sBabyName = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("name") & "之女"
                            Else
                                sBabyName = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("name") & "之男"
                            End If
                            mListMamaBaby.Add(New MamaBabyListDataModel() With {
                                        .room_no = mMamaRoom.room_no,
                                        .mama_id = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("id_card_no"),
                                        .mama_name = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("name"),
                                        .baby_name = sBabyName,
                                        .baby_no = adoBabyMainDataSet.Tables("baby_main_t").Rows(nk)("no"),
                                        .gender = sGender,
                                        .appurl = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("app_url"),
                                        .milk_brand = adoBabyMainDataSet.Tables("baby_main_t").Rows(nk)("milk_brand"),
                                        .milk_type = adoBabyMainDataSet.Tables("baby_main_t").Rows(nk)("milk_type")
                                        })
                        Next
                    Else
                        mListMamaBaby.Add(New MamaBabyListDataModel() With {
                                .room_no = mMamaRoom.room_no,
                                .mama_id = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("id_card_no"),
                                .mama_name = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("name"),
                                .baby_name = "",
                                .baby_no = 0,
                                .gender = "M",
                                .appurl = adoCustomerDataSet.Tables("customer_mama_t").Rows(0)("app_url"),
                                .milk_brand = "",
                                .milk_type = ""
                                })
                    End If
                Else
                    mListMamaBaby.Add(New MamaBabyListDataModel() With {
                                .room_no = 0,
                                .mama_id = "",
                                .mama_name = "",
                                .baby_name = "",
                                .baby_no = 0,
                                .gender = "",
                                .appurl = ""
                                .milk_brand = "",
                                .milk_type = ""
                                })
                End If

                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mMamaBabyList.returnstatus = 1
                mMamaBabyList.returndescription = "成功"
                mMamaBabyList.mamababylist = mListMamaBaby
                Call WriteLogFile(smLogFilePath, "[N_11_GetMama]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mMamaBabyList))
                Return JsonConvert.SerializeObject(mMamaBabyList)
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                mMamaBabyList.returnstatus = 0
                mMamaBabyList.returndescription = "開啟資料庫失敗" 'M0002
                Call WriteLogFile(smLogFilePath, "[N_11_GetMama]" & "step2." & "[Output] :" & JsonConvert.SerializeObject(mMamaBabyList))
                Return JsonConvert.SerializeObject(mMamaBabyList)
            End If
        Catch ex As Exception
            Call WriteLogFile(smLogFilePath, "[N_11_GetMama]" & "[Exception] :" & "mama_no:" & mama_no & ";" & ex.Message)
            mMamaBabyList.returnstatus = 0
            'mRoomList.returndescription = "取得寶寶照護儀表板資訊異常 :" & ex.Message
            mMamaBabyList.returndescription = "取得寶寶照護儀表板資訊異常 : 請聯絡維護工程師"
            Return JsonConvert.SerializeObject(mMamaBabyList)
        End Try

    End Function

End Class
