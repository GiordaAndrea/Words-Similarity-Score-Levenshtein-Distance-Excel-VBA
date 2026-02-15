Attribute VB_Name = "Similarity_Score"
Option Explicit

' Example of use in Excel: =SIMILARITY_SCORE(A2; B2)
Function SIMILARITY_SCORE(ByVal val1 As Variant, ByVal val2 As Variant) As Double
    Dim str1 As String, str2 As String
    Dim tokens1() As String, tokens2() As String
    Dim i As Long, j As Long
    Dim maxScore As Double, currentScore As Double, totalMatches As Double
    Dim uniqueWordsCount As Long
    
    If IsError(val1) Or IsError(val2) Then
        SIMILARITY_SCORE = 0
        Exit Function
    End If
    
    str1 = CStr(val1)
    str2 = CStr(val2)
    
    str1 = CleanStringNative(str1)
    str2 = CleanStringNative(str2)
    
    If Len(str1) = 0 Or Len(str2) = 0 Then
        SIMILARITY_SCORE = 0
        Exit Function
    End If
    
    tokens1 = Split(str1, " ")
    tokens2 = Split(str2, " ")
    
    Dim outerArr() As String, innerArr() As String
    If UBound(tokens1) <= UBound(tokens2) Then
        outerArr = tokens1
        innerArr = tokens2
    Else
        outerArr = tokens2
        innerArr = tokens1
    End If
    
    totalMatches = 0
    uniqueWordsCount = 0
    
    For i = LBound(outerArr) To UBound(outerArr)
        If Len(outerArr(i)) > 0 Then
            uniqueWordsCount = uniqueWordsCount + 1
            maxScore = 0
            
            For j = LBound(innerArr) To UBound(innerArr)
                If Len(innerArr(j)) > 0 Then
                    currentScore = SimilarityIsolates(outerArr(i), innerArr(j))
                    If currentScore > maxScore Then maxScore = currentScore
                    If maxScore > 0.95 Then Exit For
                End If
            Next j
            
            totalMatches = totalMatches + maxScore
        End If
    Next i
    
    If uniqueWordsCount > 0 Then
        SIMILARITY_SCORE = (totalMatches / uniqueWordsCount) * 100
    Else
        SIMILARITY_SCORE = 0
    End If
    
End Function

Private Function CleanStringNative(ByVal txt As String) As String
    Dim i As Long
    Dim charCode As Integer
    Dim result As String
    Dim lastWasSpace As Boolean
    
    txt = LCase(txt)
    result = ""
    lastWasSpace = True
    
    For i = 1 To Len(txt)
        charCode = Asc(Mid$(txt, i, 1))
        
        ' Keep only a-z (ascii 97-122)
        If charCode >= 97 And charCode <= 122 Then
            result = result & Chr(charCode)
            lastWasSpace = False
        Else
            If Not lastWasSpace Then
                result = result & " "
                lastWasSpace = True
            End If
        End If
    Next i
    
    CleanStringNative = Trim(result)
End Function

Private Function SimilarityIsolates(ByVal s1 As String, ByVal s2 As String) As Double
    Dim maxLen As Long
    Dim dist As Long
    
    If s1 = s2 Then
        SimilarityIsolates = 1
        Exit Function
    End If
    
    maxLen = Len(s1)
    If Len(s2) > maxLen Then maxLen = Len(s2)
    
    If maxLen = 0 Then
        SimilarityIsolates = 0
        Exit Function
    End If
    
    dist = LevenshteinDistance(s1, s2)
    
    SimilarityIsolates = 1 - (dist / maxLen)
End Function

Private Function LevenshteinDistance(ByVal s1 As String, ByVal s2 As String) As Long
    Dim i As Long, j As Long
    Dim len1 As Long, len2 As Long
    Dim matrix() As Long
    Dim cost As Long
    Dim min1 As Long, min2 As Long, min3 As Long
    
    len1 = Len(s1)
    len2 = Len(s2)
    
    ReDim matrix(len1, len2)
    
    For i = 0 To len1: matrix(i, 0) = i: Next i
    For j = 0 To len2: matrix(0, j) = j: Next j
    
    For i = 1 To len1
        For j = 1 To len2
            If Mid$(s1, i, 1) = Mid$(s2, j, 1) Then cost = 0 Else cost = 1
            
            min1 = matrix(i - 1, j) + 1
            min2 = matrix(i, j - 1) + 1
            min3 = matrix(i - 1, j - 1) + cost
            
            If min1 < min2 Then
                If min1 < min3 Then matrix(i, j) = min1 Else matrix(i, j) = min3
            Else
                If min2 < min3 Then matrix(i, j) = min2 Else matrix(i, j) = min3
            End If
        Next j
    Next i
    
    LevenshteinDistance = matrix(len1, len2)
End Function
