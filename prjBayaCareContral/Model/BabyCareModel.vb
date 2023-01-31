Public Class GetReturnSatusModel
    Public Property returnstatus As Int32
    Public Property returndescription As String

End Class
Public Class GetReturnSatusUrlModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property materialurl As String
End Class
Public Class GetDeCodeModel
    Public Property decode As String
End Class
Public Class GetCheckCodeModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property app_babycamera_url As String

End Class

Public Class LoginModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property emp_sn As String
    Public Property emp_name As String
    Public Property area_name As String
    Public Property dep_name As String
    Public Property job_name As String
End Class
Public Class GetEmpFnGrpModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property emp_sn As String
    Public Property fn_group As List(Of fn_groupModel)

End Class
Public Class emp_groupModel
    Public Property department_no As Int32
    Public Property department_name As String
    Public Property dep_job_title_no As Int32
    Public Property job_name As String
    Public Property fn_group As List(Of fn_groupModel)

End Class
Public Class fn_groupModel
    Public Property fn_group_no As Int32
    Public Property fn_group_name As String
    Public Property fn_page As List(Of fn_pageModel)

End Class
Public Class fn_pageModel
    Public Property fn_page_no As Int32
    Public Property fn_page_name As String
    Public Property fn_list As List(Of fn_listModel)

End Class
Public Class fn_listModel
    Public Property fn_list_no As Int32
    Public Property fn_list_name As String
End Class
Public Class SignoutModel
    Public Property returnstatus As Int32
    Public Property returndescription As String

End Class
Public Class FnGrpModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property fn_group As List(Of fn_groupModel)

End Class
Public Class GetDepJobModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property depjoblist As List(Of depjoblistModel)

End Class
Public Class depjoblistModel
    Public Property dep_name As String
    Public Property job_name As String
    Public Property job_status As Int32
    Public Property access_status As Int32
    Public Property function_status As Int32

End Class
Public Class desc_jobModel
    Public Property created_t As String
    Public Property job_desc As String
    Public Property emp_sn As String
    Public Property emp_name As String

End Class
Public Class SetDepModel
    Public Property operatemode As String
    Public Property dep_name As String
    Public Property emp_num As String
End Class
Public Class SetDepJobModel
    Public Property operatemode As String
    Public Property dep_name As String
    Public Property job_name As String
    Public Property job_status As Int32
    Public Property access_status As Int32
    Public Property function_status As Int32
    Public Property job_des As String
    Public Property emp_num As String
End Class
Public Class GetDepJobFnModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property dep_name As String
    Public Property job_name As String
    Public Property function_status As Int32
    Public Property fn_group As List(Of fn_group_permissionModel)

End Class
Public Class fn_group_permissionModel
    Public Property fn_group_no As Int32
    Public Property fn_group_name As String
    Public Property permission As Int32
    Public Property fn_page As List(Of fn_page_permissionModel)

End Class
Public Class fn_page_permissionModel
    Public Property fn_page_no As Int32
    Public Property fn_page_name As String
    Public Property permission As Int32
    Public Property fn_list As List(Of fn_list_permissionModel)

End Class
Public Class fn_list_permissionModel
    Public Property fn_list_no As Int32
    Public Property fn_list_name As String
    Public Property permission As Int32
End Class
Public Class SetDepJobFnModel
    Public Property operatemode As String
    Public Property emp_num As String
    Public Property dep_name As String
    Public Property job_name As String
    Public Property function_status As Int32
    Public Property function_desc As String
    Public Property fn_group As List(Of Setfn_group_permissionModel)
End Class
Public Class Setfn_group_permissionModel
    Public Property fn_group_no As Int32
    Public Property permission As Int32
    Public Property fn_page As List(Of Setfn_page_permissionModel)

End Class
Public Class Setfn_page_permissionModel
    Public Property fn_page_no As Int32
    Public Property permission As Int32
    Public Property fn_list As List(Of Setfn_list_permissionModel)

End Class
Public Class Setfn_list_permissionModel
    Public Property fn_list_no As Int32
    Public Property permission As Int32
End Class
Public Class GetAccGrpModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property access_ctl_list As List(Of access_ctl_listModel)

End Class
Public Class access_ctl_listModel
    Public Property floor As Int32
    Public Property area_name As String
    Public Property card_reader_num As String
    Public Property card_reader_name As String
End Class
Public Class GetDepJobAccModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property dep_name As String
    Public Property job_name As String
    Public Property access_status As Int32
    Public Property access_ctl_permission As List(Of access_ctl_permissionModel)

End Class
Public Class access_ctl_permissionModel
    Public Property area_name As String
    Public Property card_reader_num As String
    Public Property card_reader_name As String
    Public Property access_ctl_permission As Int32
End Class
Public Class SetDepJobAccModel
    Public Property operatemode As String
    Public Property emp_num As String
    Public Property dep_name As String
    Public Property job_name As String
    Public Property access_status As Int32
    Public Property access_description As String
    Public Property access_ctl_permission As List(Of access_permissionModel)
End Class
Public Class access_permissionModel
    Public Property card_reader_num As String
    Public Property access_ctl_permission As Int32

End Class
Public Class GetDepListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property deplist As List(Of DepNameListModel)
End Class
Public Class DepNameListModel
    Public Property no As Int32
    Public Property name As String
End Class
Public Class GetJobListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property joblist As List(Of JobNameListModel)
End Class
Public Class JobNameListModel
    Public Property no As Int32
    Public Property name As String
End Class
Public Class GetEmployeeModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property employeelist As List(Of employeelistModel)
End Class
Public Class employeelistModel
    Public Property dep_name As String
    Public Property job_name As String
    Public Property emp_sn As String
    Public Property emp_name As String
    Public Property access_card_no As String
    Public Property emp_status As Int32
    Public Property fnlist As String
    Public Property acclist As String
End Class
Public Class desc_employeeModel
    Public Property employee_no As Int32
    Public Property created_t As String
    Public Property employee_description As String
    Public Property employee_num As Int32
    Public Property employee_sn As String
    Public Property employee_name As String
End Class
Public Class SetEmployeeModel
    Public Property operatemode As String
    Public Property emp_sn As String
    Public Property emp_name As String
    Public Property dep_name As String
    Public Property job_name As String
    Public Property access_card_no As String
    Public Property emp_status As Int32
    Public Property emp_desc As String
    Public Property emp_num As String
End Class
Public Class SetEmpDefPwd
    Public Property emp_sn As String
    Public Property emp_num As String
End Class
Public Class SetEmpPwd
    Public Property emp_sn As String
    Public Property oldpassword As String
    Public Property newpassword As String

End Class
Public Class GetDescModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property desc_emp As List(Of List_Desc_EmpModel)
    Public Property desc_job_function As List(Of List_DescModel)
    Public Property desc_job_access As List(Of List_DescModel)
    Public Property desc_job As List(Of List_DescModel)
End Class
Public Class List_Desc_EmpModel
    Public Property emp_name As String
    Public Property emp_login_name As String
    Public Property created_t As String
    Public Property description As String
End Class
Public Class List_DescModel
    Public Property emp_name As String
    Public Property created_t As String
    Public Property description As String
End Class
Public Class GetRoomStatusCntModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property RoomStatusCnt As List(Of List_RoomStatusCnModel)
End Class
Public Class List_RoomStatusCnModel
    Public Property roomstatus_code As Int32
    Public Property roomstatus_name As String
    Public Property roomstatus_cnt As Int32
End Class
Public Class GetRoomListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property room_list As List(Of RoomlistDataModel)

End Class
Public Class RoomlistDataModel
    Public Property room_no As String
    Public Property customerlist As List(Of CustomerlistModel)
    Public Property room_light_setting As List(Of Room_Light_SettingModel)
End Class
Public Class GetBabyCameraListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property cameralist As List(Of CameraListModel)
End Class
Public Class CameraListModel
    Public Property no As Int32
    Public Property name As String
End Class
Public Class CustomerlistModel
    Public Property mama_id As String
    Public Property mama_name As String
    Public Property check_in_t As String
    Public Property check_out_t As String
    Public Property stay_in_a_hotel As Int32
End Class
Public Class Room_Light_SettingModel
    Public Property roomstatus_code As Int32
    Public Property roomstatus_name As String
    Public Property light_status As Int32
End Class
Public Class GetRoomDescModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property descroomlist As List(Of List_Desc_RoomModel)
End Class
Public Class List_Desc_RoomModel
    Public Property description As String
    Public Property created_t As String
    Public Property employee_num As Int32
    Public Property employee_name As String
End Class
Public Class GetAPPRoomLightModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property roomlightlist As List(Of APProomlightlistModel)
End Class
Public Class APProomlightlistModel
    Public Property room_no As String
    Public Property roomstatus_code As Int32
    Public Property roomstatus_name As String
    Public Property light_status As Int32
End Class
Public Class GetAPPBabyCameraModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property mama_name As String
    Public Property babydatalist As List(Of APPbabydatalisttModel)
End Class
Public Class APPbabydatalisttModel
    Public Property name As String
    Public Property gender As Int32
    Public Property birthday As String
    Public Property title As String
    Public Property birthweight As String
    Public Property peeNum As String
    Public Property pooNum As String
    Public Property mamaFeed As String
    Public Property breastmilk As String
    Public Property formulamilk As String
    Public Property temperature As String
    Public Property weight As String
    Public Property jaundice As String
    Public Property babycamera As String
End Class
Public Class GetRoomLightModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property roomlightlist As List(Of roomlightlistModel)
End Class
Public Class roomlightlistModel
    Public Property room_no As String
    Public Property light_type As Int32
    Public Property roomstatus_code As Int32
    Public Property roomstatus_name As String
    Public Property light_status As Int32
End Class
Public Class List_Desc_LightModel
    Public Property created_t As String
    Public Property description As String
    Public Property employee_num As Int32
    Public Property employee_name As String
End Class
Public Class SetRoomLightModel
    Public Property operatemode As String
    Public Property room_no As String
    Public Property employee_number As String
    Public Property description As String
    Public Property roomlightset As List(Of RoomlightsetModel)
End Class
Public Class RoomlightsetModel
    Public Property roomstatus_code As String
    Public Property status As Int32
End Class
Public Class SetAPPRoomLightModel
    Public Property operatemode As String
    Public Property room_no As String
    Public Property mama_id As String
    Public Property roomstatus_code As String
    Public Property status As Int32

End Class
Public Class APPRoomlightsetModel
    Public Property roomstatus_code As String
    Public Property status As Int32
End Class
Public Class GetCustomerModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property mama_id As String
    Public Property mama_name As String
    Public Property check_in_t As String
    Public Property check_out_t As String
    Public Property pregnancy_type As Int32
    Public Property companion As List(Of List_companionModel)
    Public Property baby As List(Of List_babyModel)
End Class
Public Class List_companionModel
    Public Property companion_id As String
    Public Property companion_name As String
    Public Property companion_phone As String
    Public Property relationship As String
    Public Property check_in_t As String
    Public Property check_out_t As String

End Class
Public Class List_babyModel
    Public Property babyId As String
    Public Property name As String
    Public Property gender As String
    Public Property birthday As String
    Public Property title As String
    Public Property birthweight As String
    Public Property peeNum As String
    Public Property pooNum As String
    Public Property mamaFeed As String
    Public Property breastmilk As String
    Public Property formulamilk As String
    Public Property temperature As String
    Public Property weight As String
    Public Property jaundice As String
End Class
Public Class GetRoomCustomerModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property created_t As String
    Public Property id_card_no As String
    Public Property name As String
    Public Property check_in_t As String
    Public Property check_out_t As String
    Public Property pregnancy_type As Int32
    Public Property app_url As String
    Public Property qrcode_url As String
    Public Property stay_in_a_hotel As Int32
    Public Property change_room_t As String
    Public Property authcode As String
    Public Property companion As List(Of CompanionModel)
    Public Property baby As List(Of BabyModel)
End Class
Public Class CompanionModel
    Public Property no As String
    Public Property companion_id As String
    Public Property companion_name As String
    Public Property companion_phone As String
    Public Property relationship As String
    Public Property check_in_t As String
    Public Property check_out_t As String
    Public Property move_in As Int32
    Public Property access_card_no As String
    Public Property access_card_status As Int32

End Class
Public Class BabyModel
    Public Property babyname As String
    Public Property birthday As String
    Public Property gender As Int32
    Public Property camera_no As Int32
    Public Property area_desc As String
End Class
Public Class Desc_customerModel
    Public Property customer_mama_no As Int32
    Public Property created_t As String
    Public Property description As String
    Public Property employee_num As Int32
    Public Property employee_name As String
End Class
Public Class SetRoomCustomerModel
    Public Property operatemode As String
    Public Property room_no As String
    Public Property id_card_no As String
    Public Property created_t As String
    Public Property name As String
    Public Property check_in_t As String
    Public Property check_out_t As String
    Public Property pregnancy_type As Int32
    Public Property stay_in_a_hotel As Int32
    Public Property change_room_t As String
    Public Property employee_number As String
    Public Property authcode As String
    Public Property description As String
End Class
Public Class SetRoomCompanionModel
    Public Property operatemode As String
    Public Property no As Int32
    Public Property room_no As String
    Public Property id_card_no As String
    Public Property created_t As String
    Public Property companion_id As String
    Public Property companion_name As String
    Public Property companion_phone As String
    Public Property relationship As String
    Public Property check_in_t As String
    Public Property check_out_t As String
    Public Property move_in As Int32
    Public Property access_card_no As String
    Public Property access_card_status As Int32
    Public Property employee_number As String
End Class
Public Class SetRoomBabyModel
    Public Property operatemode As String
    Public Property room_no As String
    Public Property id_card_no As String
    Public Property created_t As String
    Public Property babyname As String
    Public Property birthday As String
    Public Property gender As Int32
    Public Property camera_no As Int32
    Public Property employee_number As String
End Class
Public Class GetUrlModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property app_url As String
    Public Property qrcode_url As String
    Public Property app_babycamera_url As String
End Class
Public Class GetFloorListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property floorlist As List(Of FloorlistModel)
End Class
Public Class FloorlistModel
    Public Property no As Int32
    Public Property floor As Int32
End Class
Public Class GetAccessCtlListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property access_reader_cnt As Int32
    Public Property accessctlList As List(Of AccessatlListModel)
End Class
Public Class AccessatlListModel
    Public Property card_reader_num As String
    Public Property card_reader_name As String
    Public Property ip_address As String
    Public Property type As Int32
    Public Property floor As Int32
    Public Property status As Int32
    Public Property door_status As Int32
End Class
Public Class Desc_accessModel
    Public Property access_ctl_list_no As Int32
    Public Property created_t As String
    Public Property description As String
    Public Property employee_num As Int32
    Public Property employee_name As String
End Class
Public Class SetAccessCtlListModel
    Public Property operatemode As String
    Public Property card_reader_num As String
    Public Property card_reader_name As String
    Public Property ip_address As String
    Public Property type As Int32
    Public Property floor As Int32
    Public Property status As Int32
    Public Property employee_number As String
    Public Property desc_access As String

End Class
Public Class GetAccessTapModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property accesstaplist As List(Of AccesstaplistModel)
End Class
Public Class AccesstaplistModel
    Public Property created_t As String
    Public Property floor As Int32
    Public Property card_reader_num As String
    Public Property card_reader_name As String
    Public Property access_card_no As String
    Public Property ip_address As String
    Public Property employee_name As String
    Public Property employee_sn As String
    Public Property department_name As String
    Public Property job_name As String

End Class
Public Class GetAccessDetectModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property accessdetectlist As List(Of AccessdetectlistModel)
End Class
Public Class AccessdetectlistModel
    Public Property ip_address As String
    Public Property created_t As String
    Public Property floor As Int32
    Public Property card_reader_num As String
    Public Property card_reader_name As String
    Public Property status As Int32
End Class
Public Class GetAccessPunchModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property accesspunchlist As List(Of AccessPunchlistModel)
End Class
Public Class AccessPunchlistModel
    Public Property created_t As String
    Public Property work_flag As Int32
    Public Property floor As Int32
    Public Property card_reader_num As String
    Public Property card_reader_name As String
    Public Property access_card_no As String
    Public Property ip_address As String
    Public Property employee_name As String
    Public Property employee_sn As String
    Public Property department_name As String
    Public Property job_name As String
End Class
Public Class GetReaderDetectModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property readerdetectlist As List(Of ReaderdetectlistModel)
End Class
Public Class ReaderdetectlistModel
    Public Property ip_address As String
    Public Property readerstatus As String
    Public Property doorstatus As String
End Class
Public Class SetReaderOpenModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property openstatuslist As List(Of OpenstatuslistModel)
End Class
Public Class OpenstatuslistModel
    Public Property ip_address As String
    Public Property doorstatus As String
End Class
Public Class GetCameraModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property camera_list As List(Of Camera_listModel)
End Class
Public Class Camera_listModel
    Public Property camera_no As Int32
    Public Property floor As Int32
    Public Property ip_address As String
    Public Property area_desc As String
    Public Property status As Int32
    Public Property camera_group_no As Int32
    Public Property camera_group_name As String
End Class
Public Class Desc_cameraModel
    Public Property created_t As String
    Public Property camera_no As String
    Public Property description As String
End Class
Public Class SetCameraModel
    Public Property operatemode As String
    Public Property floor As Int32
    Public Property camera_group_name As String
    Public Property ip_address As String
    Public Property area_desc As String
    Public Property status As Int32
    Public Property desc_camera As String
End Class
Public Class GetCameraStreamModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property camera_stream_list As List(Of CameraStream_listModel)
End Class
Public Class CameraStream_listModel
    Public Property ip_address As String
    Public Property streamstatus As Int32
    Public Property streamurl As String
    Public Property cameraname As String
End Class
Public Class GetCameraGroupModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property camera_group_list As List(Of CameraGroup_listModel)
End Class
Public Class CameraGroup_listModel
    Public Property camera_group_no As Int32
    Public Property camera_group_name As String
End Class
Public Class SetCameraGroupModel
    Public Property operatemode As String
    Public Property bef_camera_group_name As String
    Public Property camera_group_name As String

End Class
Public Class GetPbxRecordModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property pbxrecord_list As List(Of Pbxrecord_listModel)
End Class
Public Class Pbxrecord_listModel
    Public Property ext_num As String
    Public Property dialstatus As Int32
    Public Property linesataus As Int32
    Public Property phone As String
    Public Property dial_start_t As String
    Public Property dial_end_t As String
    Public Property record_file As String
End Class
Public Class GetPbxUrgentModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property pbxurgent_list As List(Of Pbxurgent_listModel)
End Class
Public Class Pbxurgent_listModel
    Public Property ext_num As String

    Public Property explanation As String
    Public Property created_t As String
    Public Property closed_t As String
    Public Property desc_urgent As List(Of Desc_urgentModel)
End Class
Public Class Desc_urgentModel
    Public Property created_t As String
    Public Property pbx_urgent_no As String
    Public Property description As String

End Class
Public Class SetPbxUrgentModel
    Public Property operatemode As String
    Public Property pbx_urgent_no As String
    Public Property employee_sn As String
    Public Property description As String
End Class
Public Class GetPbxMapModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property pbxmap_list As List(Of Pbxmap_listModel)
End Class
Public Class Pbxmap_listModel
    Public Property floor As Int32
    Public Property ext_num As String
    Public Property recording_type As Int32
    Public Property explanation As String
    Public Property room_no As String
End Class
Public Class SetPbxMapModel
    Public Property operatemode As String
    Public Property floor As Int32
    Public Property ext_num As String
    Public Property recording_type As Int32
    Public Property explanation As String
    Public Property room_no As String
End Class
Public Class GetIoTModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property iot_list As List(Of Iot_listModel)
End Class
Public Class Iot_listModel
    Public Property floor As Int32
    Public Property name As String
    Public Property ip_address As String
    Public Property status As Int32
    Public Property hcho_alert As Single
    Public Property co2_alert As Single
    Public Property pm10_alert As Single
    Public Property temperature_alert As Single
    Public Property humidity_alert As Single
    Public Property hcho_replace As Single
    Public Property co2_replace As Single
    Public Property pm10_replace As Single
    Public Property temperature_replace As Single
    Public Property humidity_replace As Single
End Class
Public Class SetIoTModel
    Public Property operatemode As String
    Public Property floor As Int32
    Public Property name As String
    Public Property ip_address As String
    Public Property status As Int32
    Public Property hcho_alert As Single
    Public Property co2_alert As Single
    Public Property pm10_alert As Single
    Public Property temperature_alert As Single
    Public Property humidity_alert As Single
    Public Property hcho_replace As Single
    Public Property co2_replace As Single
    Public Property pm10_replace As Single
    Public Property temperature_replace As Single
    Public Property humidity_replace As Single
    Public Property employee_sn As String
End Class
Public Class GetIoTListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property iot_record As List(Of Iot_recordModel)
End Class
Public Class Iot_recordModel
    Public Property floor As Int32
    Public Property created_t As String
    Public Property ip_address As String
    Public Property name As String
    Public Property iot_type As Int32
    Public Property return_value As Single
    Public Property status As Int32

End Class
Public Class GetTemperatureModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property temperature_list As List(Of Temperature_listModel)
End Class
Public Class Temperature_listModel
    Public Property floor As Int32
    Public Property name As String
    Public Property ip_address As String
    Public Property temperature As Single
    Public Property status As Int32

End Class
Public Class SetTemperatureModel
    Public Property operatemode As String
    Public Property floor As Int32
    Public Property name As String
    Public Property ip_address As String
    Public Property temperature As Single
    Public Property status As Int32
    Public Property employee_sn As String
End Class
Public Class GetTemperatureErr
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property temperatureErr_list As List(Of TemperatureErr_listModel)
End Class
Public Class TemperatureErr_listModel
    Public Property thermal_reocrd_no As Int32
    Public Property floor As Int32
    Public Property name As String
    Public Property ip_address As String
    Public Property created_t As String
    Public Property check_status As Int32
    Public Property description As String
End Class
Public Class SetTemperatureErrModel
    Public Property operatemode As String
    Public Property thermal_reocrd_no As Int32
    Public Property name As String
    Public Property ip_address As String
    Public Property description As String
    Public Property employee_sn As String

End Class
Public Class GetAccListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property acclist As List(Of AccListModel)
End Class
Public Class AccListModel
    Public Property no As Int32
    Public Property name As String
    Public Property ipaddress As String
End Class
Public Class GetPbxUrgentListModel
    Public Property returnstatus As Int32
    Public Property refreshstatus As Int32
    Public Property returndescription As String
    Public Property pbxurgentlist As List(Of PbxUrgentListModel)
End Class
Public Class PbxUrgentListModel
    Public Property ext_num As String
    Public Property alertmsg As String
End Class
Public Class GetMaterialModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property materiallist As List(Of Material_listModel)
End Class
Public Class Material_listModel
    Public Property no As Int32
    Public Property titlename As String
    Public Property materialtype As Int32
    Public Property playtime As Int32
    Public Property filename As String
    Public Property deletedate As String
End Class
Public Class SetMaterialModel
    Public Property operatemode As String
    Public Property no As Int32
    Public Property titlename As String
    Public Property materialtype As Int32
    Public Property playtime As Int32
    Public Property filename As String
    Public Property employee_sn As String
End Class
Public Class GetTurnPlayListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property updateinfono As Int32
    Public Property updateinfo As String
    Public Property Iotname As String
    Public Property turnplaylist As List(Of TurnPlayListModel)
End Class
Public Class TurnPlayListModel
    Public Property updateinfono As Int32
    Public Property materialno As Int32
    Public Property titlename As String
    Public Property materialtype As Int32
    Public Property playtime As Int32
    Public Property filename As String
    Public Property start_date As String
    Public Property end_date As String
    Public Property start_time As String
    Public Property end_time As String
    Public Property sort_no As Int32
End Class
Public Class GetUpdateTurnPlayListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property updateinfono As Int32
    Public Property updateinfo As String
    Public Property Iotname As String
    Public Property turnplaylist As List(Of UpdateTurnPlayListModel)
End Class
Public Class UpdateTurnPlayListModel
    Public Property titlename As String
    Public Property materialtype As Int32
    Public Property playtime As Int32
    Public Property filename As String
    Public Property start_date As String
    Public Property end_date As String
    Public Property start_time As String
    Public Property end_time As String
    Public Property sort_no As Int32
End Class
Public Class GetTurnplayMateriallistModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property turnplaymateriallist As List(Of TurnplayMateriallistModel)
End Class
Public Class TurnplayMateriallistModel
    Public Property no As Int32
    Public Property titlename As String
    Public Property materialtype As Int32
    Public Property playtime As Int32
    Public Property filename As String
End Class
Public Class GetTurnPlayIotListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property iot_list As List(Of PlayIotlistModel)
End Class
Public Class PlayIotlistModel
    Public Property updateinfono As Int32
    Public Property iotno As Int32
    Public Property floor As String
    Public Property name As String
    Public Property ip_address As String
    Public Property selectstatus As Int32
End Class
Public Class SetTurnPlayListModel
    Public Property operatemode As String
    Public Property updateinfono As Int32
    Public Property materialno As Int32
    Public Property start_date As String
    Public Property end_date As String
    Public Property start_time As String
    Public Property end_time As String
    Public Property sort_no As Int32
    Public Property employee_sn As String
End Class
Public Class GetNewPlayListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property iotno As Int32
    Public Property newplaylist As List(Of NewplaylistModel)
End Class
Public Class NewplaylistModel
    Public Property materialsetno As Int32
    Public Property titlename As String
    Public Property materialtype As Int32
    Public Property playtime As Int32
    Public Property filename As String
End Class
Public Class GetIotDataModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property hcho_alert As Double
    Public Property co2_alert As Double
    Public Property pm10_alert As Double
    Public Property temperature_alert As Double
    Public Property humidity_alert As Double

End Class
Public Class GetBabyListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property babylist As List(Of BabyListDataModel)

End Class
Public Class BabyListDataModel
    Public Property room_no As String
    Public Property mama_id As String
    Public Property mama_name As String
    Public Property baby_name As String
    Public Property baby_no As Int32
    Public Property gender As String
    Public Property temperature As Double
    Public Property heartbeat As Int32
    Public Property breathe As Int32
    Public Property excretion_record_t As String
    Public Property milk_record_t As String
    Public Property days_of_birth As String
    Public Property check_in_t As String
    Public Property check_out_t As String
    Public Property parity_order As Int32
    Public Property milk_brand As String
    Public Property milk_type As String
    Public Property milk_way As String
End Class
Public Class GetBabyBasicListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property babybasiclist As List(Of BabyBasicListDataModel)

End Class
Public Class BabyBasicListDataModel
    Public Property baby_no As Int32
    Public Property babybasic_no As Int32
    Public Property record_t As String
    Public Property weight_gm As Int32
    Public Property height_cm As Double
    Public Property head_cm As Double
    Public Property temperature As Double
    Public Property heartbeat As Int32
    Public Property breathe As Int32
    Public Property breathe_type As String
    Public Property activity_level As String
    Public Property umbilical_descr As String
    Public Property skin_descr As String
    Public Property birthmark_descr As String
    Public Property rash_descr As String
    Public Property modr_descr As String
    Public Property infect_descr As String
    Public Property take_care_descr As String
End Class

Public Class GetBabyBasicInfoModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property record_t As String
    Public Property weight_gm As Int32
    Public Property height_cm As Double
    Public Property head_cm As Double
    Public Property temperature As Double
    Public Property heartbeat As Int32
    Public Property breathe As Int32
    Public Property breathe_type As String
    Public Property breathe_descr As String
    Public Property activity_level As String
    Public Property activity_descr As String
    Public Property uc_normal As Int32
    Public Property uc_fall_off As Int32
    Public Property uc_hernia As Int32
    Public Property uc_wet As Int32
    Public Property uc_secretion As Int32
    Public Property uc_secretion_color As String
    Public Property uc_secretion_quantity As String
    Public Property uc_oozing_blood As Int32
    Public Property uc_ob_color As String
    Public Property uc_ob_quantity As String
    Public Property uc_swelling As Int32
    Public Property uc_peculiar_smell As Int32
    Public Property uc_polyp As Int32
    Public Property uc_descr As String
    Public Property skin_peeling As Int32
    Public Property skin_dry As Int32
    Public Property skin_plump As Int32
    Public Property skin_pustules As Int32
    Public Property skin_et As Int32
    Public Property skin_color As String
    Public Property jaundice As Int32
    Public Property skin_descr As String
    Public Property acrocyanosis_flag As Int32
    Public Property hemangioma_flag As Int32
    Public Property vp_flag As Int32
    Public Property cal_macules_flag As Int32
    Public Property pigmentation_flag As Int32
    Public Property birthmark As String
    Public Property rash_face As Int32
    Public Property rash_hand As Int32
    Public Property rash_foot As Int32
    Public Property rash_body As Int32
    Public Property rash_descr As String
    Public Property modr_flag As Int32
    Public Property buttock_modr_a As Double
    Public Property buttock_modr_b As Double
    Public Property buttock_rash_flag As Int32
    Public Property buttock_rash_a As Double
    Public Property buttock_rash_b As Double
    Public Property buttock_broken As Int32
    Public Property buttock_broken_a As Double
    Public Property buttock_broken_b As Double
    Public Property url_flag As Int32
    Public Property uti_flag As Int32
    Public Property ot_flag As Int32
    Public Property nc_flag As Int32
    Public Property enteroviruses_flag As Int32
    Public Property in_flag As Int32
    Public Property infect_descr As String
    Public Property take_care_descr As String
End Class
Public Class GetBabyMilkListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property babymilklist As List(Of BabyMilkListDataModel)

End Class
Public Class BabyMilkListDataModel
    Public Property baby_no As Int32
    Public Property babymilk_no As Int32
    Public Property record_t As String
    Public Property feeding_setting As String
    Public Property feeding_site As String
    Public Property milk_minutes As Int32
    Public Property milk_brand As String
    Public Property milk_type As String
    Public Property milk_total As Int32
    Public Property milk_way As String
    Public Property overflowing As String
    Public Property spit_milk As String
    Public Property suck_swallow As String
End Class
Public Class GetBabyMilkInfoModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property record_t As String
    Public Property feeding_setting As String
    Public Property feeding_site As String
    Public Property milk_way As String
    Public Property milk_brand As String
    Public Property milk_type As String
    Public Property milk_total As Int32
    Public Property breastmilk_start As String
    Public Property breastmil_end As String
    Public Property milk_minutes As Int32
    Public Property overflowing As String
    Public Property spit_milk As String
    Public Property suck_swallow As String
End Class
Public Class SetBabyBasicInfoModel
    Public Property operatemode As String
    Public Property baby_no As Int32
    Public Property babybasic_no As Int32
    Public Property record_t As String
    Public Property weight_gm As Int32
    Public Property height_cm As Double
    Public Property head_cm As Double
    Public Property temperature As Double
    Public Property heartbeat As Int32
    Public Property breathe As Int32
    Public Property breathe_type As String
    Public Property breathe_descr As String
    Public Property activity_level As String
    Public Property activity_descr As String
    Public Property uc_normal As Int32
    Public Property uc_fall_off As Int32
    Public Property uc_hernia As Int32
    Public Property uc_wet As Int32
    Public Property uc_secretion As Int32
    Public Property uc_secretion_color As String
    Public Property uc_secretion_quantity As String
    Public Property uc_oozing_blood As Int32
    Public Property uc_ob_color As String
    Public Property uc_ob_quantity As String
    Public Property uc_swelling As Int32
    Public Property uc_peculiar_smell As Int32
    Public Property uc_polyp As Int32
    Public Property uc_descr As String
    Public Property skin_peeling As Int32
    Public Property skin_dry As Int32
    Public Property skin_plump As Int32
    Public Property skin_et As Int32
    Public Property skin_pustules As Int32
    Public Property skin_color As String
    Public Property jaundice As Int32
    Public Property skin_descr As String
    Public Property acrocyanosis_flag As Int32
    Public Property hemangioma_flag As Int32
    Public Property vp_flag As Int32
    Public Property cal_macules_flag As Int32
    Public Property pigmentation_flag As Int32
    Public Property birthmark As String
    Public Property rash_face As Int32
    Public Property rash_hand As Int32
    Public Property rash_foot As Int32
    Public Property rash_body As Int32
    Public Property rash_descr As String
    Public Property modr_flag As Int32
    Public Property buttock_modr_a As Double
    Public Property buttock_modr_b As Double
    Public Property buttock_rash_flag As Int32
    Public Property buttock_rash_a As Double
    Public Property buttock_rash_b As Double
    Public Property buttock_broken As Int32
    Public Property buttock_broken_a As Double
    Public Property buttock_broken_b As Double
    Public Property url_flag As Int32
    Public Property uti_flag As Int32
    Public Property ot_flag As Int32
    Public Property nc_flag As Int32
    Public Property enteroviruses_flag As Int32
    Public Property in_flag As Int32
    Public Property infect_descr As String
    Public Property take_care_descr As String
End Class
Public Class SetBabyMilkInfoModel
    Public Property operatemode As String
    Public Property baby_no As Int32
    Public Property babymilk_no As Int32
    Public Property feeding_setting As String
    Public Property feeding_site As String
    Public Property milk_way As String
    Public Property milk_brand As String
    Public Property milk_type As String
    Public Property milk_total As Int32
    Public Property breastmilk_start As String
    Public Property breastmil_end As String
    Public Property milk_minutes As Int32
    Public Property overflowing As String
    Public Property spit_milk As String
    Public Property suck_swallow As String

End Class
Public Class GetMamaBabyListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property mamababylist As List(Of MamaBabyListDataModel)

End Class
Public Class MamaBabyListDataModel
    Public Property room_no As String
    Public Property mama_id As String
    Public Property mama_name As String
    Public Property baby_name As String
    Public Property baby_no As Int32
    Public Property gender As String
    Public Property appurl As String
    Public Property milk_brand As String
    Public Property milk_type As String
    Public Property milk_way As String
End Class
Public Class GetBabyExcretionListModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property babyexcretionlist As List(Of BabyExcretionListDataModel)

End Class
Public Class BabyExcretionListDataModel
    Public Property baby_no As Int32
    Public Property baby_excretion_no As Int32
    Public Property record_t As String
    Public Property butt_red_r As Double
    Public Property butt_red_l As Double
    Public Property butt_rash_r As Double
    Public Property butt_rash_l As Double
    Public Property butt_broken_r As Double
    Public Property butt_broken_l As Double
    Public Property urine_mete As String
    Public Property urine_color As String
    Public Property defecation_color As String
    Public Property defecation_mete As String
    Public Property defecation_type As String
End Class
Public Class GetBabyExcretionInfoModel
    Public Property returnstatus As Int32
    Public Property returndescription As String
    Public Property record_t As String
    Public Property butt_red_r As Double
    Public Property butt_red_l As Double
    Public Property butt_rash_r As Double
    Public Property butt_rash_l As Double
    Public Property butt_broken_r As Double
    Public Property butt_broken_l As Double
    Public Property urine_mete As String
    Public Property urine_color As String
    Public Property urine_desc As String
    Public Property defecation_color As String
    Public Property defecation_mete As String
    Public Property defecation_type As String
    Public Property defecation_desc As String
End Class
Public Class SetBabyExcretionInfoModel
    Public Property operatemode As String
    Public Property baby_no As Int32
    Public Property baby_excretion_no As Int32
    Public Property record_t As String
    Public Property butt_red_r As Double
    Public Property butt_red_l As Double
    Public Property butt_rash_r As Double
    Public Property butt_rash_l As Double
    Public Property butt_broken_r As Double
    Public Property butt_broken_l As Double
    Public Property urine_mete As String
    Public Property urine_color As String
    Public Property urine_desc As String
    Public Property defecation_color As String
    Public Property defecation_mete As String
    Public Property defecation_type As String
    Public Property defecation_desc As String
End Class