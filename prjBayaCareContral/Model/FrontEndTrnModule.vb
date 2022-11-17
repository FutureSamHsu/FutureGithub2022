Imports System.IO
Imports System.Net
Module FrontEndTrnModule
    Public Function GetMamaBabyData(ByVal sUrl As String, ByVal sMamaId As String, ByRef sReturnString As String) As Boolean
        GetMamaBabyData = False
        Try
            sUrl = sUrl + "/getMamaBaby"
            Dim request As HttpWebRequest = CType(WebRequest.Create(sUrl), HttpWebRequest)
            request.Method = "POST"
            request.ContentType = "application/x-www-form-urlencoded;charset=utf-8"
            Dim postParams As NameValueCollection = System.Web.HttpUtility.ParseQueryString(String.Empty)
            postParams.Add("mamaId", sMamaId)
            Dim byteArray As Byte() = Encoding.UTF8.GetBytes(postParams.ToString())

            Using reqStream As Stream = request.GetRequestStream()
                reqStream.Write(byteArray, 0, byteArray.Length)
            End Using

            Dim responseStr As String = ""

            Using response As WebResponse = request.GetResponse()

                Using sr As StreamReader = New StreamReader(response.GetResponseStream(), Encoding.UTF8)
                    responseStr = sr.ReadToEnd()
                End Using
            End Using
            sReturnString = responseStr

            GetMamaBabyData = True

        Catch ex As Exception
            GetMamaBabyData = False
        End Try

    End Function
    Public Function SetLightStatus(ByVal sUrl As String, ByVal sRoomNo As String, ByVal sRoomLight As String, ByRef sReturnString As String) As Boolean
        SetLightStatus = False
        Try
            sUrl = sUrl + "/notifyLightStatus"
            Dim request As HttpWebRequest = CType(WebRequest.Create(sUrl), HttpWebRequest)
            request.Method = "POST"
            request.ContentType = "application/x-www-form-urlencoded;charset=utf-8"
            Dim postParams As NameValueCollection = System.Web.HttpUtility.ParseQueryString(String.Empty)
            postParams.Add("roomNo", sRoomNo)
            postParams.Add("light", sRoomLight)
            Dim byteArray As Byte() = Encoding.UTF8.GetBytes(postParams.ToString())

            Using reqStream As Stream = request.GetRequestStream()
                reqStream.Write(byteArray, 0, byteArray.Length)
            End Using

            Dim responseStr As String = ""

            Using response As WebResponse = request.GetResponse()

                Using sr As StreamReader = New StreamReader(response.GetResponseStream(), Encoding.UTF8)
                    responseStr = sr.ReadToEnd()
                End Using
            End Using
            sReturnString = responseStr

            SetLightStatus = True

        Catch ex As Exception
            SetLightStatus = False
        End Try

    End Function
    Public Function SetUrl(ByVal sUrl As String, ByVal mamaId As String, ByVal appURL As String, ByVal webBabyURL As String, ByVal status As String, ByRef sReturnString As String) As Boolean
        SetUrl = False
        Try
            sUrl = sUrl + "/uploadMamaURL"
            Dim request As HttpWebRequest = CType(WebRequest.Create(sUrl), HttpWebRequest)
            request.Method = "POST"
            request.ContentType = "application/x-www-form-urlencoded;charset=utf-8"
            Dim postParams As NameValueCollection = System.Web.HttpUtility.ParseQueryString(String.Empty)
            postParams.Add("mamaId", mamaId)
            postParams.Add("appURL", appURL)
            postParams.Add("webBabyURL", webBabyURL)
            postParams.Add("status", status)
            Dim byteArray As Byte() = Encoding.UTF8.GetBytes(postParams.ToString())

            Using reqStream As Stream = request.GetRequestStream()
                reqStream.Write(byteArray, 0, byteArray.Length)
            End Using

            Dim responseStr As String = ""

            Using response As WebResponse = request.GetResponse()

                Using sr As StreamReader = New StreamReader(response.GetResponseStream(), Encoding.UTF8)
                    responseStr = sr.ReadToEnd()
                End Using
            End Using
            sReturnString = responseStr

            SetUrl = True

        Catch ex As Exception
            SetUrl = False
        End Try

    End Function
End Module
