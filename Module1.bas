Attribute VB_Name = "Module1"
Sub Permission()
Dim Username As String
Dim Password As String
Dim LookupPassword As Variant
Dim LookupPermission As Variant

Username = Range("G10")
Password = Range("G12")

LookupPassword = Application.VLookup(Username, Range("UsernameTbl"), 2, 0)
LookupPermission = Application.VLookup(Username, Range("UsernameTbl"), 3, 0)


If IsError(LookupPassword) Then
MsgBox "Username or Password is Incorrect!"
Exit Sub

ElseIf Password <> LookupPassword Then
MsgBox "Username or Password is Incorrect!"
Exit Sub


ElseIf LookupPermission = "Data Entry" Then

Sheets("Main Page").Visible = True
Sheets("SearchBox").Visible = True
Sheets("Main Page").Activate

ActiveSheet.Unprotect "abaja123"





ElseIf LookupPermission = "FollowUp" Then

Sheets("Wo Followup").Visible = True
Sheets("Wo Followup").Activate

ActiveSheet.Unprotect "abaja123"




ElseIf LookupPermission = "GIS" Then

Sheets("GIS Report").Visible = True
Sheets("GIS Report").Activate

ActiveSheet.Unprotect "abaja123"



ElseIf LookupPermission = "View" Then


Sheets("Dashboard").Visible = True
Sheets("InProgressDashboard").Visible = True
Sheets("ExcutedDashboard").Visible = True
Sheets("Tables").Visible = True
Sheets("SearchBox").Visible = True
Sheets("InProgress").Visible = True
Sheets("Excuted").Visible = True

Sheets("Dashboard").Activate
ActiveSheet.Unprotect "abaja123"
ActiveSheet.Cells.Locked = True
ActiveSheet.Protect "abaja123"



ElseIf LookupPermission = "Admin" Then

Sheets("Main Page").Visible = True
Sheets("Wo Followup").Visible = True
Sheets("GIS Report").Visible = True
Sheets("Dashboard").Visible = True
Sheets("InProgressDashboard").Visible = True
Sheets("ExcutedDashboard").Visible = True
Sheets("Tables").Visible = True
Sheets("SearchBox").Visible = True
Sheets("InProgress").Visible = True
Sheets("Excuted").Visible = True
Sheets("Gate Pass").Visible = True
Sheets("MATERIAL").Visible = True
Sheets("Username and Password").Visible = True


Sheets("Main Page").Activate
ActiveSheet.Unprotect "abaja123"

Else

MsgBox "Username or Password is Incorrect!"

End If


End Sub

