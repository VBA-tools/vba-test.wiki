Hi man,

I really like the TDD classes and I probably use them quite a lot in Excel.
However, I have encountered an issue, which is not tracked. E.g., if the test fails, because of some error, it is not encountered in the report. This is the case:

`
Public Sub TDD_TEST()

    On Error Resume Next
    
    Dim specs                       As New SpecSuite
    
    specs.It("T001").Expect(2).ToEqual 2
    specs.It("T002").Expect(2 / 0).ToEqual 2
    
    InlineRunner.RunSuite specs
    
    On Error GoTo 0
    
End Sub
`

It would return just 

`= PASS (1 of 1 passed) = 02.11.2016 10:28:36 =========================`

and we would not realize that there was a second test that failed from the report.
Is there a way to fix it? :) I was thinking of one in my previous pull request, but it does not handle it as well.

Thanks for reading :)

Vitosh K. Doynov