
https://stackoverflow.com/questions/9401378/pass-vba-dictionary

To avoid the error add the Microsoft Scripting Runtime (in Tools -> References).
Simplified example:

`Sub test_dict()`<br/>
    `Dim dict As New Scripting.Dictionary`<br/>
    `Call process(dict)`<br/>
`End Sub`<br/>
<br/>
`Sub process_dict(dict As Scripting.Dictionary)`<br/>
    `MsgBox dict.Count`<br/>
`End Sub`<br/>

方法二：<br/>
> Sub aaa(dict As Object)<br/>
> Set dict = CreateObject("Scripting.Dictionary")<br/>
> ...<br/>
> process dict<br/> 
> End Sub<br/>

> Sub process(dict As Object)<br/>
>     MsgBox dict.Count<br/>
> End Sub<br/>