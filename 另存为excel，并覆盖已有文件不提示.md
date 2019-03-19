
>         '步骤6.1: 将tb1/2产生为单独文件，作为邮件附件
>         '按规则生成文件名
>         NfileFull = Application.ThisWorkbook.Path & "\待核销收款明细_" & Format(Now(), "yyyymmdd_") & cell.Value & ".xlsx"
>         NfileNew = Application.ThisWorkbook.Path & "\待认领收款明细_" & Format(Now(), "yyyymmdd_") & cell.Value & ".xlsx"
>         
>         Application.DisplayAlerts = False '取消保存工作表的弹出框提示
>         
>         With ThisWorkbook<br/>
>             If NewReceipts = "Y" Then<br/>
>                 '复制tb0到文件NfileNew<br/>
>                 .Sheets("tb2").Copy<br/>
>                 ActiveWorkbook.SaveAs NfileNew, FileFormat:=51, AccessMode:=xlExclusive, ConflictResolution:=Excel.XlSaveConflictResolution.xlLocalSessionChanges<br/>
>                 ActiveWorkbook.Close<br/>
>                 
>             End If<br/>
>             .Sheets("tb1").Copy<br/>
>             ActiveWorkbook.SaveAs NfileFull, FileFormat:=51, AccessMode:=xlExclusive, ConflictResolution:=Excel.XlSaveConflictResolution.xlLocalSessionChanges<br/>
>             ActiveWorkbook.Close<br/>
>             
>         End With<br/>
>         Application.DisplayAlerts = True<br/>
