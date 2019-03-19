>         '步骤6.1: 将tb1/2产生为单独文件，作为邮件附件
>         '按规则生成文件名
>         NfileFull = Application.ThisWorkbook.Path & "\待核销收款明细_" & Format(Now(), "yyyymmdd_") & cell.Value & ".xlsx"
>         NfileNew = Application.ThisWorkbook.Path & "\待认领收款明细_" & Format(Now(), "yyyymmdd_") & cell.Value & ".xlsx"
>         
>         Application.DisplayAlerts = False '取消保存工作表的弹出框提示
>         
>         With ThisWorkbook
>             If NewReceipts = "Y" Then
>                 '复制tb0到文件NfileNew
>                 .Sheets("tb2").Copy
>                 ActiveWorkbook.SaveAs NfileNew, FileFormat:=51, AccessMode:=xlExclusive, ConflictResolution:=Excel.XlSaveConflictResolution.xlLocalSessionChanges
>                 ActiveWorkbook.Close
>                 
>             End If
>             .Sheets("tb1").Copy
>             ActiveWorkbook.SaveAs NfileFull, FileFormat:=51, AccessMode:=xlExclusive, ConflictResolution:=Excel.XlSaveConflictResolution.xlLocalSessionChanges
>             ActiveWorkbook.Close
>             
>         End With
>         Application.DisplayAlerts = True
> 