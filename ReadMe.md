Option Explicit


' Public tokens() As Token
' Public idx As Integer
Public dicConfig As Dictionary
Public rootNode As Empty

Function CreateTreeNode(tokensList As Collection) As ExprNode
    Dim newNode As ExprNode
    if rootNode Is Nothing Then
        Set rootNode = New ExprNode
        Set newNode = rootNode
    Else 
        Set newNode = New ExprNode
    End If

    if tokensList.Length = 1 and (tokensList(0).Type = "Number" or tokensList(0).Type = "Variable" or tokensList(0).Type = "String") then
        newNode.Token = tokensList(0)
        Set CreateTreeNode = newNode
        Exit Function
    End if
    
    Dim tempTokens As new Collection
    Dim stackCount As Integer 
    Dim currentToken As Token
    while tokensList.Count > 0
        idx = 1
        currentToken = tokensList(idx)
        if (currentToken.Type = "Number" or currentToken.Type = "Variable" or currentToken.Type = "String") then
            tempTokens.Add tokensList(idx)
            tokensList.Remove idx
            Exit Function
        end if
        if currentToken.Type = "Function" then
            list = getArguments(tokensList)

            ' handle replace function
            if currentToken.Value = "Replace" then 
                if list.Count = 2 then
                    newNode.Token = currentToken
                    newNode.Left = CreateTreeNode(tempTokens, newNode) 
                    newNode.Right = CreateTreeNode(list(1), newNode)
                end if
                else 
                    ' throw error 
                    Err.Raise vbObjectError + 513, "CreateTreeNode", "Function " & currentToken.Value & " requires 2 arguments."
                End if
            End If

            tokensList.Remove idx
        End if

        if currentToken.Type = "Operator" then
            list = getArguments(tokensList)
                if list.Count = 1 then
                    Dim newNode As New ExprNode
                    newNode.Token = currentToken
                    newNode.Left = CreateTreeNode(tempTokens, newNode) 
                    
                end if
                else 
                    ' throw error 
                    Err.Raise vbObjectError + 513, "CreateTreeNode", "Operator " & currentToken.Value & " requires 2 arguments."
                End if
            End If
            tokensList.Remove idx
        End if

    Wend
        
End Function

Function getArguments(ByRef tokensList As Collection) As Collection
    Dim returnList As new Collection
    Dim tempTokens As new Collection
    Dim stackCount As Integer 
    stackCount = 0
    Dim currentToken As Token
    while tokensList.Count > 0
        idx = 1
        currentToken = tokensList(idx)

        if (currentToken.Type = "Number" or currentToken.Type = "Variable" or currentToken.Type = "String" or currentToken.Type = "Attribute") then
            tempTokens.Add currentToken
            tokensList.Remove idx
            Exit Function
        end if

        if (currentToken.Type = "Function") then
            tempTokens.Add currentToken
            tokensList.Remove idx
            stackCount = stackCount + 1
        end if

        if (currentToken.Type = "Delimiter" and  currentToken.Value=",") then
            if (stackCount = 0) then
                returnList.Add tempTokens
                Set tempTokens = New Collection
            else 
                tempTokens.Add currentToken
            end if
            tokensList.Remove idx
        end if        

        if (currentToken.Type = "Delimiter" and currentToken.Value = ")") then
            stackCount = stackCount - 1
            tokensList.Remove idx
            if (stackCount = 0) then
                returnList.Add tempTokens
                getArguments = returnList
                Exit Function
        end if
    WEnd
    returnList.Add tempTokens
    getArguments = returnList
End Function

Public Sub TestCreateTreeNode()
    ' Example: tokens for -(3+4)*sin(x)
    Dim tArr(0 To 10) As Token
    tArr(0).Value = "-": tArr(0).Type = "Operator"
    tArr(1).Value = "(": tArr(1).Type = "LeftParen"
    tArr(2).Value = "3": tArr(2).Type = "Number"
    tArr(3).Value = "+": tArr(3).Type = "Operator"
    tArr(4).Value = "4": tArr(4).Type = "Number"
    tArr(5).Value = ")": tArr(5).Type = "RightParen"
    tArr(6).Value = "*": tArr(6).Type = "Operator"
    tArr(7).Value = "sin": tArr(7).Type = "Function"
    tArr(8).Value = "(": tArr(8).Type = "LeftParen"
    tArr(9).Value = "x": tArr(9).Type = "Identifier"
    tArr(10).Value = ")": tArr(10).Type = "Delimiter"

    Dim root As ExprNode
    Set root = CreateTreeNode(tArr)
    If root Is Nothing Then
        Debug.Print "CreateTreeNode returned Nothing (parse error)"
    Else
        Debug.Print "Tree: "; DumpTree(root)
    End If
End Sub

End Function


// ExprNode.cls 
Option Explicit
Public Token As Token
Public Left As ExprNode
Public Right As ExprNode
Public Parent As ExprNode

Public Value As String
Public Type As String

