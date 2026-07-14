Public Class department_t
    Public Property no As Int32
    Public Property department_name As String
    Public Property created_t As DateTime
    Public Property modfy_t As DateTime
    Public Property employee_no As Int32
    Public Property employee_num As Int32
End Class
Public Class dep_job_title_t
    Public Property no As Int32
    Public Property department_no As Int32
    Public Property job_name As String
    Public Property created_t As DateTime
    Public Property modify_t As DateTime
    Public Property job_status As Int32
    Public Property access_status As Int32
    Public Property function_status As Int32
End Class
Public Class employee_t
    Public Property no As Int32
    Public Property employee_sn As String
    Public Property name As String
    Public Property access_card_no As String
    Public Property status As Int32
    Public Property description As String
    Public Property password As String
    Public Property created_t As DateTime
    Public Property modify_t As DateTime
    Public Property employee_num As Int32
    Public Property default_setting_no As Int32
End Class
Public Class emp_group_t
    Public Property no As Int32
    Public Property department_no As Int32
    Public Property dep_job_title_no As Int32
    Public Property employee_no As Int32
    Public Property employee_num As Int32
    Public Property created_t As DateTime
End Class
Public Class fn_group_t
    Public Property no As Int32
    Public Property group_name As String
    Public Property dep_job_title_no As Int32
    Public Property permission As Int32
    Public Property sort As Int32
End Class
Public Class fn_page_t
    Public Property no As Int32
    Public Property fn_group_no As Int32
    Public Property fn_page_name As String
    Public Property permission As Int32
    Public Property sort As Int32
End Class
Public Class fn_list_t
    Public Property no As Int32
    Public Property fn_group_no As Int32
    Public Property function_page_no As Int32
    Public Property fn_list_name As String
    Public Property permission As Int32
    Public Property sort As Int32
End Class
Public Class default_setting_t
    Public Property no As Int32
    Public Property name As String
    Public Property floor As Int32
End Class
Public Class access_ctl_list_t
    Public Property no As Int32
    Public Property default_setting_no As Int32
    Public Property card_reader_num As String
    Public Property name As String
    Public Property ip_address As String
    Public Property type As Int32
    Public Property modify_t As DateTime
    Public Property status As Int32
    Public Property door_status As Int32
End Class
Public Class access_ctl_permission_t
    Public Property no As Int32
    Public Property access_ctl_list_no As Int32
    Public Property dep_job_title_no As Int32
    Public Property permission As Int32
End Class
Public Class pbx_map_t
    Public Property no As Int32
    Public Property ext_num As String
    Public Property ip_address As String
    Public Property recording_type As Int32
    Public Property explanation As String
    Public Property default_setting_no As Int32
    Public Property room_list_no As Int32
End Class
Public Class thermal_t
    Public Property no As Int32
    Public Property default_setting_no As Int32
    Public Property name As String
    Public Property ip_address As String
    Public Property temperature As Int32
    Public Property modify_t As DateTime
    Public Property status As Int32
    Public Property employee_num As Int32
End Class
Public Class iot_t
    Public Property no As Int32
    Public Property default_setting_no As Int32
    Public Property name As String
    Public Property ip_address As String
    Public Property hcho_alert As Double
    Public Property co2_alert As Double
    Public Property pm10_alert As Double
    Public Property temperature_alert As Double
    Public Property humidity_alert As Double
    Public Property modify_t As DateTime
    Public Property status As Int32
    Public Property employee_num As Int32
    Public Property hcho_replace As Double
    Public Property co2_replace As Double
    Public Property pm10_replace As Double
    Public Property temperature_replace As Double
    Public Property humidity_replace As Double
End Class
Public Class room_list_t
    Public Property no As Int32
    Public Property default_setting_no As Int32
    Public Property room_name As String
    Public Property room_no As String
End Class
Public Class light_setting_t
    Public Property no As Int32
    Public Property code As Int32
    Public Property name As String
    Public Property r As Int32
    Public Property g As Int32
    Public Property b As Int32
    Public Property light_type As Int32
End Class
Public Class room_light_setting_t
    Public Property no As Int32
    Public Property room_list_no As Int32
    Public Property light_setting_no As Int32
    Public Property status As Int32
    Public Property modify_t As DateTime
    Public Property employee_num As Int32
    Public Property customer_mama_no As Int32
    Public Property ip_address As String
End Class
Public Class customer_mama_t
    Public Property no As Int32
    Public Property room_list_no As Int32
    Public Property id_card_no As String
    Public Property name As String
    Public Property check_in_t As DateTime
    Public Property check_out_t As DateTime
    Public Property pregnancy_type As Int32
    Public Property app_url As String
    Public Property qrcode_url As String
    Public Property stay_in_a_hotel As Int32
    Public Property change_room_t As DateTime
    Public Property created_t As DateTime
    Public Property modify_t As DateTime
    Public Property authcode As String
End Class
Public Class customer_companion_t
    Public Property no As Int32
    Public Property customer_mama_no As Int32
    Public Property room_list_no As Int32
    Public Property id_card_no As String
    Public Property name As String
    Public Property check_in_t As DateTime
    Public Property check_out_t As DateTime
    Public Property phone As String
    Public Property relationship As String
    Public Property move_in As Int32
    Public Property access_card_no As String
    Public Property access_card_status As Int32
    Public Property created_t As DateTime
    Public Property modify_t As DateTime
    Public Property employee_num As Int32
    Public Property card_serial_num As Int32
End Class
Public Class customer_baby_t
    Public Property no As Int32
    Public Property customer_mama_no As Int32
    Public Property camera_no As Int32
    Public Property name As String
    Public Property birthday As DateTime
    Public Property gender As Int32
    Public Property modify_t As DateTime
    Public Property created_t As DateTime
End Class
Public Class camera_group_t
    Public Property no As Int32
    Public Property camera_group_name As String
End Class
Public Class camera_t
    Public Property no As Int32
    Public Property default_setting_no As Int32
    Public Property camera_group_no As Int32
    Public Property status As Int32
    Public Property area_desc As String
    Public Property created_t As DateTime
    Public Property modify_t As DateTime
    Public Property ip_address As String
End Class
Public Class room_rtsp_t
    Public Property no As Int32
    Public Property room_no As String
    Public Property rtsp_url As String
    Public Property status As Int32
    Public Property camip As String
    Public Property camws As String
    Public Property aescode As String
End Class
Public Class material_t
    Public Property no As Int32
    Public Property title_name As String
    Public Property material_type As Int32
    Public Property sec_of_time As Int32
    Public Property filename As String
    Public Property created_t As DateTime
    Public Property mod_t As DateTime
    Public Property del_t As DateTime
    Public Property employee_num As Int32
End Class
Public Class update_info_t
    Public Property no As Int32
    Public Property update_date As DateTime
    Public Property employee_num As String
    Public Property iot_no As Int32
End Class
Public Class update_info_edit_t
    Public Property no As Int32
    Public Property update_date As DateTime
    Public Property employee_num As String
    Public Property iot_no As Int32
    Public Property update_state As Int32
End Class
Public Class now_play_info_t
    Public Property nowplayno As Int32
    Public Property playmode As Int32
End Class

Public Class messagecode_t
    Public Property no As Int32
    Public Property messagecode As String
    Public Property messagename As String
End Class