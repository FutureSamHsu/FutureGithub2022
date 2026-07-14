Imports System
Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Web.Configuration
Imports Newtonsoft.Json
Imports System.Security.Cryptography


Module Tool
    Public Const FixedKeyString As String = "Key2@25"
    Dim smDbIP As String = WebConfigurationManager.AppSettings("DbIp").ToString()
    Public Function encode(ByVal sCodestr As String) As String '加密字串
        Dim base64Str As String = System.Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(sCodestr))
        encode = base64Str
    End Function
    Public Function decode(ByVal sCodestr As String) As String '解密字串
        Dim str As String = System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(sCodestr))
        decode = str
    End Function
    ' 由固定金鑰衍生出 256-bit 的 Key
    Private Function GetAesKey() As Byte()
        Using sha256 As SHA256 = SHA256.Create()
            Return sha256.ComputeHash(Encoding.UTF8.GetBytes(FixedKeyString))
        End Using
    End Function
    ''' <summary>
    ''' 使用寫死金鑰進行 AES 加密，輸出為 Base64（IV 自動隨機產生並前置）
    ''' </summary>
    Public Function Encrypt(plainText As String) As String
        Dim key As Byte() = GetAesKey()
        Using aes As Aes = Aes.Create()
            aes.Key = key
            aes.Mode = CipherMode.CBC
            aes.Padding = PaddingMode.PKCS7
            aes.GenerateIV()

            Using ms As New MemoryStream()
                ' 1. 寫入 IV
                ms.Write(aes.IV, 0, aes.IV.Length)

                ' 2. 用不寫 BOM 的 UTF8Encoding
                Using cs As New CryptoStream(ms, aes.CreateEncryptor(), CryptoStreamMode.Write)
                    Dim utf8NoBom As New UTF8Encoding(False)   ' <- 關鍵 (False 表示不產生 BOM)
                    Using sw As New StreamWriter(cs, utf8NoBom)
                        sw.Write(plainText)
                        sw.Flush()
                    End Using
                End Using

                ' 3. 輸出 Hex
                Dim allBytes As Byte() = ms.ToArray()
                Return BitConverter.ToString(allBytes).Replace("-", "")
            End Using
        End Using
    End Function
    ''' <summary>
    ''' 使用寫死金鑰進行 AES 解密，輸入為前置 IV 的 Base64
    ''' </summary>
    Public Function Decrypt(hexCipherText As String) As String
        ' 1. 把 Hex 字串拆回位元組
        Dim fullCipher As Byte() = New Byte(hexCipherText.Length \ 2 - 1) {}
        For i As Integer = 0 To fullCipher.Length - 1
            fullCipher(i) = Convert.ToByte(hexCipherText.Substring(i * 2, 2), 16)
        Next

        ' 2. 拆出前 16 bytes 當 IV
        Dim iv(15) As Byte
        Array.Copy(fullCipher, 0, iv, 0, iv.Length)

        ' 3. 拆出剩下的密文
        Dim cipherBytes(fullCipher.Length - iv.Length - 1) As Byte
        Array.Copy(fullCipher, iv.Length, cipherBytes, 0, cipherBytes.Length)

        ' 4. 取得相同的 AES Key，並設定
        Dim key As Byte() = GetAesKey()
        Using aes As Aes = Aes.Create()
            aes.Key = key
            aes.IV = iv
            aes.Mode = CipherMode.CBC
            aes.Padding = PaddingMode.PKCS7

            ' 5. 解密
            Using ms As New MemoryStream()
                Using cs As New CryptoStream(ms, aes.CreateDecryptor(), CryptoStreamMode.Write)
                    cs.Write(cipherBytes, 0, cipherBytes.Length)
                    cs.FlushFinalBlock()
                End Using
                ' 6. 讀回 UTF-8 明文
                Return Trim(Encoding.UTF8.GetString(ms.ToArray()))
            End Using
        End Using
    End Function
    Public Function TestMaMaGetMamaBabyData(ByVal sMamaId As String, ByRef sReturnString As String) As Boolean
        TestMaMaGetMamaBabyData = False
        Try

            Dim responseStr As String = ""
            Select Case sMamaId
                Case "N222286645"
                    responseStr = "{""api"":""01"",""msgCode"":""00"",""mamaId"":""N222286645"",""mamaName"":""郝美"",""inDate"":""2021-10-06"",""outDate"":""2021-11-05"",""authCode"":""030150"",""babyQty"":1,""partnerName"":"""",""partnerId"":"""",""partnerPhone"":"""",""cardStartDate"":"""",""cardEndDate"":"""",""partnerRelation"":"""",""babyArr"":[{""babyId"":""0000000093"",""name"":""A"",""gender"":""男"",""birthday"":""2021-10-06"",""title"":"""",""birthWeight"":"""",""peeNum"":"""",""pooNum"":"""",""mamaFeed"":"""",""breastMilk"":"""",""formulaMilk"":"""",""temperature"":"""",""weight"":"""",""jaundice"":""""}]}"
                Case "A225958710"
                    responseStr = "{""api"":""01"",""msgCode"":""00"",""mamaId"":""A225958710"",""mamaName"":""郝歡喜"",""inDate"":""2021-10-06"",""outDate"":""2021-11-05"",""authCode"":""030152"",""babyQty"":1,""partnerName"":"""",""partnerId"":"""",""partnerPhone"":"""",""cardStartDate"":"""",""cardEndDate"":"""",""partnerRelation"":"""",""babyArr"":[{""babyId"":""0000000095"",""name"":""A"",""gender"":""女"",""birthday"":""2021-10-06"",""title"":"""",""birthWeight"":"""",""peeNum"":"""",""pooNum"":"""",""mamaFeed"":"""",""breastMilk"":"""",""formulaMilk"":"""",""temperature"":"""",""weight"":"""",""jaundice"":""""}]}"
                Case "S209128920"
                    responseStr = "{""api"":""01"",""msgCode"":""00"",""mamaId"":""S209128920"",""mamaName"":""郝心肝"",""inDate"":""2021-10-06"",""outDate"":""2021-11-05"",""authCode"":""030153"",""babyQty"":1,""partnerName"":"""",""partnerId"":"""",""partnerPhone"":"""",""cardStartDate"":"""",""cardEndDate"":"""",""partnerRelation"":"""",""babyArr"":[{""babyId"":""0000000096"",""name"":""A"",""gender"":""男"",""birthday"":""2021-10-06"",""title"":"""",""birthWeight"":"""",""peeNum"":"""",""pooNum"":"""",""mamaFeed"":"""",""breastMilk"":"""",""formulaMilk"":"""",""temperature"":"""",""weight"":"""",""jaundice"":""""}]}"
                Case "L252020205"
                    responseStr = "{""api"":""01"",""msgCode"":""00"",""mamaId"":""L252020205"",""mamaName"":""郝萌"",""inDate"":""2021-10-06"",""outDate"":""2021-11-05"",""authCode"":""030154"",""babyQty"":1,""partnerName"":"""",""partnerId"":"""",""partnerPhone"":"""",""cardStartDate"":"""",""cardEndDate"":"""",""partnerRelation"":"""",""babyArr"":[{""babyId"":""0000000097"",""name"":""A"",""gender"":""女"",""birthday"":""2021-10-06"",""title"":"""",""birthWeight"":"""",""peeNum"":"""",""pooNum"":"""",""mamaFeed"":"""",""breastMilk"":"""",""formulaMilk"":"""",""temperature"":"""",""weight"":"""",""jaundice"":""""}]}"
                Case Else
                    responseStr = "{""api"":""01"",""msgCode"":""02""}"
            End Select
            sReturnString = responseStr
            TestMaMaGetMamaBabyData = True

        Catch ex As Exception
            TestMaMaGetMamaBabyData = False
        End Try
    End Function
    Public Function ChkLiveCnt(ByVal sMama_ID As String, ByVal sInDate As String, ByVal sOutDate As String, ByRef nCnt As Int32) As Boolean
        Dim sSql As String = ""
        Dim nTotalCnt As Int32 = 0
        Try
            '判斷媽媽是否重複BOOK
            sSql = "SELECT * FROM customer_mama_t WHERE id_card_no ='" & sMama_ID & "' AND check_in_t<='" & sInDate & "' AND check_out_t>='" & sInDate & "' AND stay_in_a_hotel=1"
            nTotalCnt = nTotalCnt + Query(sSql)
            sSql = "SELECT * FROM customer_mama_t WHERE id_card_no ='" & sMama_ID & "' AND check_in_t<='" & sInDate & "' AND check_out_t>='" & sInDate & "' AND stay_in_a_hotel=2"
            nTotalCnt = nTotalCnt + Query(sSql)
            sSql = "SELECT * FROM customer_mama_t WHERE id_card_no ='" & sMama_ID & "' AND check_in_t<='" & sOutDate & "' AND check_out_t>='" & sOutDate & "' AND stay_in_a_hotel=1"
            nTotalCnt = nTotalCnt + Query(sSql)
            sSql = "SELECT * FROM customer_mama_t WHERE id_card_no ='" & sMama_ID & "' AND check_in_t<='" & sOutDate & "' AND check_out_t>='" & sOutDate & "' AND stay_in_a_hotel=2"
            nTotalCnt = nTotalCnt + Query(sSql)
            sSql = "SELECT * FROM customer_mama_t WHERE id_card_no ='" & sMama_ID & "' AND check_in_t>='" & sInDate & "' AND check_out_t<='" & sOutDate & "' AND stay_in_a_hotel=1"
            nTotalCnt = nTotalCnt + Query(sSql)
            sSql = "SELECT * FROM customer_mama_t WHERE id_card_no ='" & sMama_ID & "' AND check_in_t>='" & sInDate & "' AND check_out_t<='" & sOutDate & "' AND stay_in_a_hotel=2"
            nTotalCnt = nTotalCnt + Query(sSql)
            '回傳
            nCnt = nTotalCnt
            Return True
        Catch ex As Exception
            Return False
        End Try
    End Function
    Public Function ChkRoomLiveCnt(ByVal nRoom_list_no As Int32, ByVal sInDate As String, ByVal sOutDate As String, ByRef nCnt As Int32) As Boolean
        Dim sSql As String = ""
        Dim nTotalCnt As Int32 = 0
        Try
            '判斷是否可以入住
            sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =" & nRoom_list_no & " AND check_in_t<='" & sInDate & "' AND check_out_t>='" & sInDate & "' AND stay_in_a_hotel=1"
            nTotalCnt = nTotalCnt + Query(sSql)
            sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =" & nRoom_list_no & " AND check_in_t<='" & sInDate & "' AND check_out_t>='" & sInDate & "' AND stay_in_a_hotel=2"
            nTotalCnt = nTotalCnt + Query(sSql)
            sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =" & nRoom_list_no & " AND check_in_t<='" & sOutDate & "' AND check_out_t>='" & sOutDate & "' AND stay_in_a_hotel=1"
            nTotalCnt = nTotalCnt + Query(sSql)
            sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =" & nRoom_list_no & " AND check_in_t<='" & sOutDate & "' AND check_out_t>='" & sOutDate & "' AND stay_in_a_hotel=2"
            nTotalCnt = nTotalCnt + Query(sSql)
            sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =" & nRoom_list_no & " AND check_in_t>='" & sInDate & "' AND check_out_t<='" & sOutDate & "' AND stay_in_a_hotel=1"
            nTotalCnt = nTotalCnt + Query(sSql)
            sSql = "SELECT * FROM customer_mama_t WHERE room_list_no =" & nRoom_list_no & " AND check_in_t>='" & sInDate & "' AND check_out_t<='" & sOutDate & "' AND stay_in_a_hotel=2"
            nTotalCnt = nTotalCnt + Query(sSql)
            '回傳
            nCnt = nTotalCnt
            Return True
        Catch ex As Exception
            Return False
        End Try
    End Function
    Public Function Query(ByVal sSql As String) As Int32
        Try
            Dim adoConnection As New MySqlConnector.MySqlConnection
            '開啟資料庫連結
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                Dim adoDaCustomer As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsCustomer As New DataSet
                Dim adoCbCustomer As New MySqlConnector.MySqlCommandBuilder(adoDaCustomer)
                adoDaCustomer.Fill(adoDsCustomer, "customer_mama_t")
                Dim nCnt As Int32 = adoDsCustomer.Tables("customer_mama_t").Rows.Count
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                Return nCnt
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                Return 0
            End If
        Catch ex As Exception
            Return 0
        End Try

    End Function
    Public Function SetCheckOutRoomCard(access_card_no As String, sAreaNmae As String) As Boolean
        '公區門禁及媽媽房設定
        Dim mReturn As New GetReturnSatusModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim sSql As String = ""
        Try
            Dim adoConnection As New MySqlConnector.MySqlConnection
            '開啟資料庫連結
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                Dim mCompanion As New customer_companion_t
                Dim mRoom As New room_list_t
                If GetCompanion(adoConnection, access_card_no.Trim, mCompanion) Then
                    If GetRoom(adoConnection, mCompanion.room_list_no, mRoom) Then
                        '房門卡設定
                        If wsWeakControl.A02_SetCardInfo(mRoom.room_no, DateTime.Now.AddMonths(-1).ToString("yyyyMMddHHmmss"), DateTime.Now.AddMonths(-1).ToString("yyyyMMddHHmmss")).bReturnFlag Then
                            '門禁卡設定
                            If sAreaNmae = "內湖" Then
                                Select Case mRoom.default_setting_no
                                    Case 1
                                        sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no =4 ORDER BY access_ctl_list_no"
                                    Case 2
                                        sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no = 3 ORDER BY access_ctl_list_no"
                                    Case 3
                                        sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no = 2 ORDER BY access_ctl_list_no"
                                End Select
                            ElseIf sAreaNmae = "新竹" Then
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
                            For ni = 0 To nAccess_CtlCount - 1
                                '取得讀卡機IPADDRES
                                Dim mAccessCtlList As New access_ctl_list_t
                                If GetAccessCtlListData(adoConnection, adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows(ni)("access_ctl_list_no"), mAccessCtlList) Then
                                    If mAccessCtlList.type = 0 And mAccessCtlList.status = 1 Then
                                        '門禁卡號寫入讀卡機
                                        wsWeakControl.E06_DelAllAccessControlMachineCardContent(mAccessCtlList.ip_address, 1621, mCompanion.card_serial_num.ToString, "00000", "00000", "0")
                                    ElseIf mAccessCtlList.type = 0 And mAccessCtlList.status = 1 Then
                                        '門禁卡號寫入考勤機
                                        wsWeakControl.E03_SetAttendanceMachineCardContent(mAccessCtlList.ip_address, 1621, mCompanion.card_serial_num.ToString, "00000", "00000", "0")
                                    End If
                                Else
                                    adoConnection.Close()
                                    adoConnection.Dispose()
                                    adoConnection = Nothing
                                    Return False
                                End If
                            Next
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            Return True
                        Else
                            adoConnection.Close()
                            adoConnection.Dispose()
                            adoConnection = Nothing
                            Return False
                        End If
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        Return False
                    End If
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    Return False
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                Return False
            End If
        Catch ex As Exception
            Return False
        End Try
    End Function
    Public Function SetCheckOutRoomAccCard(access_card_no As String, sAreaNmae As String) As Boolean
        '公區門禁及媽媽房設定
        Dim mReturn As New GetReturnSatusModel
        Dim wsWeakControl As New WeakControl.CathayWeakControl()
        Dim sSql As String = ""
        Try
            Dim adoConnection As New MySqlConnector.MySqlConnection
            '開啟資料庫連結
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                Dim mCompanion As New customer_companion_t
                Dim mRoom As New room_list_t
                If GetCompanion(adoConnection, access_card_no.Trim, mCompanion) Then
                    If GetRoom(adoConnection, mCompanion.room_list_no, mRoom) Then
                        '門禁卡設定
                        If sAreaNmae = "內湖" Then
                            Select Case mRoom.default_setting_no
                                Case 1
                                    sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no =4 ORDER BY access_ctl_list_no"
                                Case 2
                                    sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no = 3 ORDER BY access_ctl_list_no"
                                Case 3
                                    sSql = "SELECT * FROM access_ctl_permission_t WHERE permission=1 AND dep_job_title_no = 2 ORDER BY access_ctl_list_no"
                            End Select
                        ElseIf sAreaNmae = "新竹" Then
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
                        For ni = 0 To nAccess_CtlCount - 1
                            '取得讀卡機IPADDRES
                            Dim mAccessCtlList As New access_ctl_list_t
                            If GetAccessCtlListData(adoConnection, adoAccess_CtlDataSet.Tables("access_ctl_permission_t").Rows(ni)("access_ctl_list_no"), mAccessCtlList) Then
                                If mAccessCtlList.type = 0 And mAccessCtlList.status = 1 Then
                                    '門禁卡號寫入讀卡機
                                    'wsWeakControl.E06_DelAllAccessControlMachineCardContent(mAccessCtlList.ip_address, 1621, mCompanion.card_serial_num.ToString, Mid(access_card_no, 1, 5), Mid(access_card_no, 7, 5), "0")
                                    wsWeakControl.E06_DelAllAccessControlMachineCardContent(mAccessCtlList.ip_address, 1621, mCompanion.card_serial_num.ToString, "00000", "00000", "0")
                                End If
                            Else
                                adoConnection.Close()
                                adoConnection.Dispose()
                                adoConnection = Nothing
                                Return False
                            End If
                        Next
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        Return True
                    Else
                        adoConnection.Close()
                        adoConnection.Dispose()
                        adoConnection = Nothing
                        Return False
                    End If
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    Return False
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                Return False
            End If
        Catch ex As Exception
            Return False
        End Try
    End Function
    Public Function Getin_ser(ByVal sGetType As String) As Int32
        Try
            Dim adoConnection As New MySqlConnector.MySqlConnection
            '開啟資料庫連結
            adoConnection.ConnectionString = DbConString(smDbIP)
            adoConnection.Open()
            If adoConnection.State = ConnectionState.Open Then '開啟資料庫
                Dim sSql As String = "SELECT * FROM in_ser WHERE gettype='" & sGetType & "'"
                Dim nIn_ser As Int32 = 0
                Dim adoDaIn_ser As New MySqlConnector.MySqlDataAdapter(sSql, adoConnection)
                Dim adoDsIn_ser As New DataSet
                Dim adoCbIn_ser As New MySqlConnector.MySqlCommandBuilder(adoDaIn_ser)
                Dim adoDataRowIn_ser As DataRow
                adoDaIn_ser.Fill(adoDsIn_ser, "In_ser")
                If adoDsIn_ser.Tables("In_ser").Rows.Count <> 0 Then
                    adoDataRowIn_ser = adoDsIn_ser.Tables("In_ser").Rows(0)
                    nIn_ser = adoDataRowIn_ser("in_ser")
                    If nIn_ser = 1900 Then
                        nIn_ser = 1000
                    Else
                        nIn_ser = nIn_ser + 1
                    End If
                    adoDaIn_ser.UpdateCommand = adoCbIn_ser.GetUpdateCommand
                    adoDataRowIn_ser("in_ser") = nIn_ser
                    adoDaIn_ser.Update(adoDsIn_ser.Tables("In_ser"))
                    adoDsIn_ser.Tables("In_ser").AcceptChanges()
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    Return nIn_ser
                Else
                    adoConnection.Close()
                    adoConnection.Dispose()
                    adoConnection = Nothing
                    Return 0
                End If
            Else
                adoConnection.Close()
                adoConnection.Dispose()
                adoConnection = Nothing
                Return 0
            End If
        Catch ex As Exception
            Return 0
        End Try

    End Function
    Public Function F03_Pux_Request(ByVal sIpA As String, ByVal sIpB As String, ByVal sFile As String) As String
        'sPhoneNum ="-1" 代表全部話機 60.249.185.78
        '回傳 JOSN STRING
        'get_triggering_log
        'del_triggering_log
        'cancel_triggering_event
        '"0" -> 呼叫
        '"2" -> 應答
        '"4" -> 取消/掛斷
        Dim sUrl As String = ""
        Dim sTemp As String = ""
        Try
            sUrl = "http://" + sIpA + "/ajax_request_rec_and_tran_ex.php?variable=" + sFile + "&SourceIP=" + sIpB

            Dim postData As String = ""
            Dim tempcookies As New CookieContainer
            Dim encoding As New UTF8Encoding
            Dim byteData As Byte() = encoding.GetBytes(postData)
            Dim postreq As HttpWebRequest = DirectCast(HttpWebRequest.Create(sUrl), HttpWebRequest)
            postreq.Method = "GET"
            postreq.KeepAlive = True
            postreq.CookieContainer = tempcookies
            postreq.UserAgent = "Mozilla/5.0 (Windows; U; Windows NT 6.1; ru; rv:1.9.2.3) Gecko/20100401 Firefox/4.0 (.NET CLR 3.5.30729"
            postreq.ContentType = "application/x-www-form-urlencoded"
            Dim postresponse As HttpWebResponse
            postresponse = DirectCast(postreq.GetResponse, HttpWebResponse)
            tempcookies.Add(postresponse.Cookies)
            Dim postreqreader As New StreamReader(postresponse.GetResponseStream())
            Dim thepage As String = postreqreader.ReadToEnd
            If Mid(thepage, 1, 7) = "Success" Then
                Return "http://" + sIpA + "/download_rec_file.php?variable=" + sFile
            Else
                Return ""
            End If

        Catch ex As Exception
            Return ""
        End Try

    End Function
    Public Function WriteLogFile(ByVal sFilePath As String, ByVal sLogData As String) As Boolean
        Try
            WriteLogFile = False
            Dim sFilename As String = Now.ToString("yyyy-MM-dd") & "_Log4Api.txt"
            sFilename = sFilePath & sFilename
            If File.Exists(sFilename) = False Then
                'LOG檔不存在 新增新的LOG檔
                Dim fs As FileStream = File.Create(sFilename)
                fs.Close()
            End If

            'Dim fileReader As System.IO.StreamReader
            'fileReader = My.Computer.FileSystem.OpenTextFileReader(sFilename)
            'Dim stringReader As String
            'stringReader = fileReader.ReadToEnd
            'fileReader.Close()

            sLogData = Now.ToString("yyyy-MM-dd HH:mm:ss") & " : " & sLogData
            Dim sfile As System.IO.StreamWriter
            sfile = My.Computer.FileSystem.OpenTextFileWriter(sFilename, True)
            sfile.WriteLine(sLogData)
            sfile.Close()
            WriteLogFile = True
        Catch ex As Exception
            WriteLogFile = False
        End Try
    End Function
    Public Function DbConString(ByVal sDbIP As String) As String
        DbConString = "server=" & sDbIP & ";port=3306;user id=dbuser;password=Future2@21;database=postpartumcenter;charset=utf8;"
    End Function
End Module
