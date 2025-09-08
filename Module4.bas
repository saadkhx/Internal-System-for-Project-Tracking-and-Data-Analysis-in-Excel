Attribute VB_Name = "Module4"
Sub Macro4()
Attribute Macro4.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Macro4 Macro
'

'
    Application.CutCopyMode = False
    Application.CutCopyMode = False
    Application.CutCopyMode = False
    Sheets("Main Page").Range("Wo_Form[#All]").AdvancedFilter Action:= _
        xlFilterCopy, CriteriaRange:=Range("O1:O2"), CopyToRange:=Range("A1:K1"), _
        Unique:=False
End Sub
