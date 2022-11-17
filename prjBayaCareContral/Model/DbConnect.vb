Module DbConnect
    'Public adogMainConnection As New MySql.Data.MySqlClient.MySqlConnection 'API 共用資料庫連結
    'Public adogCodeConnection As New MySql.Data.MySqlClient.MySqlConnection 'API 共用資料庫連結
    'Public adogMainConnection As New MySqlConnector.MySqlConnection 'API 共用資料庫連結
    'Public adogCodeConnection As New MySqlConnector.MySqlConnection 'API 共用資料庫連結
    'Public Function OpenDb(ByVal sDbMod) As Boolean
    '    '開啟指定環境的資料庫連結
    '    Try
    '        OpenDb = False 'function預設值
    '        If (adogMainConnection.State = ConnectionState.Closed) Then
    '            Select Case sDbMod
    '                Case "MASTER"
    '                    adogMainConnection.ConnectionString = "server=10.20.32.201;port=3306;user id=dbuser;password=Future2@21;database=postpartumcenter;charset=utf8;"
    '                    adogMainConnection.Open()
    '                    OpenDb = True
    '                Case "SLAVE"
    '                    adogMainConnection.ConnectionString = "server=10.20.32.203;port=3306;user id=dbuser;password=Future2@21;database=postpartumcenter;charset=utf8;"
    '                    adogMainConnection.Open()
    '                    OpenDb = True
    '                Case "STG209"
    '                    adogMainConnection.ConnectionString = "server=10.20.32.209;port=3306;user id=dbuser;password=Future2@21;database=postpartumcenter;charset=utf8;"
    '                    adogMainConnection.Open()
    '                    OpenDb = True
    '                Case "STG232"
    '                    adogMainConnection.ConnectionString = "server=10.20.32.232;port=3306;user id=dbuser;password=Future2@21;database=postpartumcenter;charset=utf8;"
    '                    adogMainConnection.Open()
    '                    OpenDb = True
    '                Case "DEV"
    '                    adogMainConnection.ConnectionString = "server=10.1.1.11;port=3306;user id=dbuser;password=Future2@21;database=postpartumcenter;charset=utf8;"
    '                    adogMainConnection.Open()
    '                    OpenDb = True
    '            End Select
    '        Else
    '            OpenDb = True
    '        End If

    '    Catch ex As Exception
    '        Call WriteLogFile("D:\Log4Api\", "[OpenDb]" & "Exception:" & ex.Message)
    '        OpenDb = False
    '    End Try

    'End Function
    'Public Function OpenCodeDb(ByVal sDbMod) As Boolean
    '    '開啟指定環境的資料庫連結
    '    Try
    '        OpenCodeDb = False 'function預設值
    '        If (adogCodeConnection.State = ConnectionState.Closed) Then
    '            Select Case sDbMod
    '                Case "MASTER"
    '                    adogCodeConnection.ConnectionString = "server=10.20.32.201;port=3306;user id=dbuser;password=Future2@21;database=postpartumcenter;charset=utf8;"
    '                    adogCodeConnection.Open()
    '                    OpenCodeDb = True
    '                Case "SLAVE"
    '                    adogCodeConnection.ConnectionString = "server=10.20.32.203;port=3306;user id=dbuser;password=Future2@21;database=postpartumcenter;charset=utf8;"
    '                    adogCodeConnection.Open()
    '                    OpenCodeDb = True
    '                Case "STG209"
    '                    adogCodeConnection.ConnectionString = "server=10.20.32.209;port=3306;user id=dbuser;password=Future2@21;database=postpartumcenter;charset=utf8;"
    '                    adogCodeConnection.Open()
    '                    OpenCodeDb = True
    '                Case "STG232"
    '                    adogCodeConnection.ConnectionString = "server=10.20.32.232;port=3306;user id=dbuser;password=Future2@21;database=postpartumcenter;charset=utf8;"
    '                    adogCodeConnection.Open()
    '                    OpenCodeDb = True
    '                Case "DEV"
    '                    adogCodeConnection.ConnectionString = "server=10.1.1.11;port=3306;user id=dbuser;password=Future2@21;database=postpartumcenter;charset=utf8;"
    '                    adogCodeConnection.Open()
    '                    OpenCodeDb = True
    '            End Select
    '        Else
    '            OpenCodeDb = True
    '        End If
    '    Catch ex As Exception
    '        Call WriteLogFile("D:\Log4Api\", "[OpenCodeDb]" & "Exception:" & ex.Message)
    '        OpenCodeDb = False
    '    End Try

    'End Function
    'Public Function CloseDb() As Boolean
    '    '關閉資料庫連結
    '    Try
    '        CloseDb = False 'function預設值
    '        adogMainConnection.Close()
    '        CloseDb = True
    '    Catch ex As Exception
    '        Call WriteLogFile("D:\Log4Api\", "[CloseDb]" & "Exception:" & ex.Message)
    '        CloseDb = False
    '    End Try

    'End Function
    'Public Function CloseCodeDb() As Boolean
    '    '關閉資料庫連結
    '    Try
    '        CloseCodeDb = False 'function預設值
    '        adogCodeConnection.Close()
    '        CloseCodeDb = True
    '    Catch ex As Exception
    '        Call WriteLogFile("D:\Log4Api\", "[CloseCodeDb]" & "Exception:" & ex.Message)
    '        CloseCodeDb = False
    '    End Try

    'End Function

End Module
