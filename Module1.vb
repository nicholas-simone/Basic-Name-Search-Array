' EmployeeNameSearch.vb - This program asks the user for a name and searches the array for the name.  
' Input:  Interactive
' Output: Found the name or did not find the name.  Also indicates the size of the array searched.
Option Explicit On
Option Strict On
Module Module1
    Sub Main()

        ' Initialized array of employee last names
        Dim EmployeeLNames() As String = {"Antonelli", "Chen", "Cobb", "Johnson", "Kaylor", "King", "Lagares", "Smith", "Robinson", "Zillman"}
        Dim LName As String                  'Name that we will be using in the search
        Dim FoundIt As Boolean = False      ' Flag variable
        Dim X As Integer                    ' Loop control variable

        ' Get user input
        LName = InputBox$("Enter Employee Last Name: ")

        ' TO DO:  Use a For loop to loop through each item in the array

        For X = 0 To EmployeeLNames.Length - 1 Step 1
            If LName = EmployeeLNames(X) Then
                FoundIt = True
            End If
        Next

        Console.WriteLine("Searched an array of size " & EmployeeLNames.Length)

        If FoundIt = True Then
            Console.WriteLine("Name " & LName & " found")
        Else
            Console.WriteLine(LName & " is not an employee.")
        End If

        '       TO DO:  Inside the For loop compare the Name variable against the current item in the array using an If statement
        '               If there is a match, set the flag FoundIt to true. 

        ' TO DO:  Display the size of the array in an output message

        ' TO DO: Test to see if the name was found or not and output the appropriate message (see assignment).

        Console.WriteLine("Press any key to exit.")
        Console.ReadKey()
    End Sub
End Module
