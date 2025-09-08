VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Workbook_BeforeClose(Cancel As Boolean)

Sheets("Main Page").Visible = xlVeryHidden
Sheets("Wo Followup").Visible = xlVeryHidden
Sheets("GIS Report").Visible = xlVeryHidden
Sheets("Username and Password").Visible = xlVeryHidden
Sheets("Dashboard").Visible = xlVeryHidden
Sheets("InProgressDashboard").Visible = xlVeryHidden
Sheets("ExcutedDashboard").Visible = xlVeryHidden
Sheets("Tables").Visible = xlVeryHidden
Sheets("SearchBox").Visible = xlVeryHidden
Sheets("InProgress").Visible = xlVeryHidden
Sheets("Excuted").Visible = xlVeryHidden
Sheets("Gate Pass").Visible = xlVeryHidden
Sheets("MATERIAL").Visible = xlVeryHidden

Sheets("Log in").Range("G10").Value = ""
Sheets("Log in").Range("G12").Value = ""

ActiveWorkbook.Save

End Sub
