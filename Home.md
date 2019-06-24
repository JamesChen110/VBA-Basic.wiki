加线框
Range.borders.weight=xlthin
 
'新建工作簿，并且设置只有一个sheet页
Application.sheetsinnewwork=1
Wb_new=workbook.add
 
'填充颜色
Rang.interior.colorindex=44
 
'把时间改为一天中最后一刻
Int(selection.value)+cdate("23:59:59")
 
'判断是否是筛选状态
If .filtermode=true then .showalldata
 
'移动复制模板sheet页
Sheet4.copy after:=wb_new.sheets(1)
Sheet4.visible=xlSheetHidden'
 
'遍历文件夹
For Each fs In CreateObject("scripting.filesystemobject").GetFolder(FolderPath & "\").Files
    If LCase(fs.Name) Like "*.xls*" And (Not LCase(fs.Name) Like "*$*") Then
     '
    End If
Next
 
'四舍五入
Round(4.45,1)=4.4
Format(4.45,"0.0")=4.5
Worksheetfunction.round(4.45,1)=4.5
Cint(4.5)=4
Cint(5.5)=6
Int(4.45*10+0.5)/10=4.5
 
'重置数组
Redim preserve arr1(1 to 2 ,1 to count)
 
'给生成文件路径添加超链接
Wk.sheets("工具").hyperlinks.add wk.sheets("工具").range("d14"),newfile.fullname
 
'排序
Range().sort keys1:=cells(1,1),order1:=xldescending,keys2:=cells(1,2),order2:=xldescending,keys3:=cells(1,3),order3:=xldescending,header:=xlyes
 
'判断是否存在当前文件夹
Path =myPath&"\"&myFile
If Dir (path,vbdirectory)="" then
Mkdir path
End if
 
'合并单元格，在空的单元格填值，比如e3:e4是合并单元格
range("a4").MergeArea(1)
 
'返回单元格位置
Set target=range("s1")
Target.adress(0,0)=a1
Target.adress=$a$1
 
'添加工作表并命名
Sheets.add(after:=sheets(sheets.count).name:="汇总"
 
'清除工作簿密码
If  wkb.haspassword then wkb.saveas,,""
 
'判断字符串是否为纯数字，范围
48<asc(ff)<57
 
'选择文件夹
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    Application.EnableEvents = True
    With Target
        Select Case .Address(0, 0)
            Case "G4"
            .Offset(, -2).Value = browse(msoFileDialogFilePicker, "请选择" & .Offset(, -4).Value)
            Case "G6", "G8"
             .Offset(, -2).Value = browse(msoFileDialogFolderPicker, "请选择存放位置" & .Offset(, -4).Value)
        End Select
    End With
End Sub
Private Function browse(Optional filedialogtype As MsoFileDialogType = msoFileDialogFilePicker, Optional title As String) As String
    Static bAgain As Boolean
    With Application.FileDialog(filedialogtype)
        If Not bAgain Then
            .InitialFileName = ThisWorkbook.Path & "\"
            bAgain = True
        End If
        If Not IsMissing(title) Then .title = title
        If filedialogtype <> 4 Then
            .AllowMultiSelect = False
            If filedialogtype <> 2 Then
                .Filters.Add "excel", "*.xls;*.xlsx;*.xlsb;*.xlsm", 1
            End If
        End If
        If .Show = -1 Then
            browse = .SelectedItems(1)
        Else
            browse = ""
        End If
    End With
End Function
 
 '金额转中文大写
pubilc function dbnum(rmb) as string
         dim amount as  string 
         amount =worksheet function. text $(rmb,"[DBNUM2] [$-804] general")
            if instr(amount,".")=0 then
                  dbnum=amount &"元整"
            else
                 if len(amount)-instrrev(amount,".",-1)=1 then
                       dbnum=replace$(amount,".","元")&"角"
                 else
                       denum =replace$(left$(amount,len(amount)-1),".","元")&"角" & right$(amount,1)&"分"
                  end if 
           end  if 
end function

Sub test()
    For i = 1 To 4
        If Cells(i, 1) = "" Then
           Cells(i, 2) = "空值"
        Else
           If IsNumeric(Cells(i, 1)) = True Then Cells(i, 2) = "数字"
           If Cells(i, 1) Like "*[a-zA-Z]*" Then Cells(i, 2) = "英文"
           If Cells(i, 1) Like "*[一-龥]*" Then Cells(i, 2) = "中文"
        End If
    Next
End Sub