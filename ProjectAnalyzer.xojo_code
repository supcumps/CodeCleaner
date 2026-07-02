#tag Class
Protected Class ProjectAnalyzer
	#tag Method, Flags = &h0
		Sub Constructor()
		  ElementLookup = New Dictionary
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub AnalyzeDeepNesting(method As CodeElement, depth As Integer)
		  // Private Sub AnalyzeDeepNesting(method As CodeElement, depth As Integer)
		  Var suggestion As New RefactoringSuggestion(method, "NESTING", "MEDIUM")
		  suggestion.Title = "Deep Nesting (" + depth.ToString + " levels)"
		  suggestion.Description = "Deeply nested code is hard to read and understand."
		  
		  If depth > 5 Then
		    suggestion.Priority = "HIGH"
		  End If
		  
		  suggestion.Suggestions.Add("Use guard clauses with early returns to reduce nesting")
		  suggestion.Suggestions.Add("Extract nested blocks into separate methods")
		  suggestion.Suggestions.Add("Consider inverting conditions to flatten the structure")
		  suggestion.Suggestions.Add("")
		  suggestion.Suggestions.Add("Example refactoring:")
		  suggestion.Suggestions.Add("  Instead of:  If condition1 Then")
		  suggestion.Suggestions.Add("                 If condition2 Then")
		  suggestion.Suggestions.Add("                   // do work")
		  suggestion.Suggestions.Add("  Use:         If Not condition1 Then Return")
		  suggestion.Suggestions.Add("               If Not condition2 Then Return")
		  suggestion.Suggestions.Add("               // do work")
		  
		  method.RefactoringSuggestions.Add(suggestion)
		  
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub AnalyzeErrorHandling()
		  // Analyze error handling patterns in all methods
		  
		  Logger.Log("=== Starting Error Handling Analysis ===")
		  
		  For Each element As CodeElement In GetMethodElements()  
		    If element.Code.Trim = "" Then Continue
		    
		    // Detect error handling patterns
		    Var cleaned As String = CleanCodeForAnalysis(element.Code)
		    element.HasTryCatch = DetectTryCatchBlocks(cleaned)
		    element.HasDatabaseOperations = DetectDatabaseOperations(cleaned)
		    element.HasFileOperations = DetectFileOperations(cleaned)
		    element.HasNetworkOperations = DetectNetworkOperations(cleaned)
		    element.HasTypeConversions = DetectTypeConversions(cleaned)
		    
		    // Create error patterns for risky operations without error handling
		    If Not element.HasTryCatch Then
		      If element.HasDatabaseOperations Then
		        Var pattern As New ErrorPattern
		        pattern.Element = element
		        pattern.PatternType = "DATABASE"
		        pattern.RiskLevel = "HIGH"
		        pattern.Description = "Database operations without Try/Catch"
		        element.RiskyPatterns.Add(pattern)
		      End If
		      
		      If element.HasFileOperations Then
		        Var pattern As New ErrorPattern
		        pattern.Element = element
		        pattern.PatternType = "FILE_IO"
		        pattern.RiskLevel = "HIGH"
		        pattern.Description = "File operations without Try/Catch"
		        element.RiskyPatterns.Add(pattern)
		      End If
		      
		      If element.HasNetworkOperations Then
		        Var pattern As New ErrorPattern
		        pattern.Element = element
		        pattern.PatternType = "NETWORK"
		        pattern.RiskLevel = "HIGH"
		        pattern.Description = "Network operations without Try/Catch"
		        element.RiskyPatterns.Add(pattern)
		      End If
		      
		      If element.HasTypeConversions Then
		        Var pattern As New ErrorPattern
		        pattern.Element = element
		        pattern.PatternType = "TYPE_CONVERSION"
		        pattern.RiskLevel = "MEDIUM"
		        pattern.Description = "Type conversions without error handling"
		        element.RiskyPatterns.Add(pattern)
		      End If
		    End If
		  Next
		  
		  Logger.Log("=== Error Handling Analysis Complete ===")
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub AnalyzeFileForRelationships(content As String)
		  // Track context and find method calls
		  
		  Var cp As New CodeParser
		  Var lines() As String = content.Split(EndOfLine)
		  Var currentModule As String = ""
		  Var currentClass As String = ""
		  Var currentMethodFullPath As String = ""
		  Var inMethod As Boolean = False
		  
		  For Each line As String In lines
		    line = line.Trim
		    
		    If line.Trim = "" Then Continue
		    
		    cp.ProcessLineForRelationships(line, currentModule, currentClass, _
		    currentMethodFullPath, inMethod)
		  Next
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub AnalyzeHighComplexity(method As CodeElement)
		  // Private Sub AnalyzeHighComplexity(method As CodeElement)
		  Var suggestion As New RefactoringSuggestion(method, "COMPLEXITY", "HIGH")
		  suggestion.Title = "High Cyclomatic Complexity (" + method.CyclomaticComplexity.ToString + ")"
		  suggestion.Description = "This method has high complexity, making it difficult to understand and test."
		  
		  // Count conditional statements
		  Var ifCount As Integer = CountOccurrencesInString(method.Code.Uppercase, " IF ")
		  Var caseCount As Integer = CountOccurrencesInString(method.Code.Uppercase, " CASE ")
		  
		  If ifCount > 5 Then
		    suggestion.Suggestions.Add("Extract " + ifCount.ToString + " conditional checks into separate validation methods")
		    suggestion.Suggestions.Add("Use guard clauses (early returns) to reduce nesting")
		  End If
		  
		  If caseCount > 0 Then
		    suggestion.Suggestions.Add("Consider using a Dictionary or Strategy pattern instead of Select/Case")
		  End If
		  
		  If method.CyclomaticComplexity > 15 Then
		    suggestion.Suggestions.Add("URGENT: Split this method into smaller, focused methods")
		    suggestion.Suggestions.Add("Target complexity: < 10 per method")
		  Else
		    suggestion.Suggestions.Add("Refactor to reduce complexity below 10")
		  End If
		  
		  method.RefactoringSuggestions.Add(suggestion)
		  
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub AnalyzeLongMethod(method As CodeElement)
		  // Private Sub AnalyzeLongMethod(method As CodeElement)
		  Var suggestion As New RefactoringSuggestion(method, "LENGTH", "MEDIUM")
		  suggestion.Title = "Long Method (" + method.LinesOfCode.ToString + " lines)"
		  suggestion.Description = "This method is too long, making it hard to understand its purpose."
		  
		  If method.LinesOfCode > 100 Then
		    suggestion.Priority = "HIGH"
		    suggestion.Suggestions.Add("URGENT: This method is extremely long - split into multiple methods")
		  End If
		  
		  suggestion.Suggestions.Add("Identify distinct logical sections and extract them into separate methods")
		  suggestion.Suggestions.Add("Target: Keep methods under 30 lines for better readability")
		  suggestion.Suggestions.Add("Look for repeated code blocks that can be extracted")
		  
		  // Check for comments that indicate sections
		  If method.Code.Contains("// ") Or method.Code.Contains("' ") Then
		    suggestion.Suggestions.Add("Your comments suggest natural break points - each commented section could be a method")
		  End If
		  
		  method.RefactoringSuggestions.Add(suggestion)
		  
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub AnalyzeManyParameters(method As CodeElement)
		  // Private Sub AnalyzeManyParameters(method As CodeElement)
		  Var suggestion As New RefactoringSuggestion(method, "PARAMETERS", "MEDIUM")
		  suggestion.Title = "Too Many Parameters (" + method.ParameterCount.ToString + ")"
		  suggestion.Description = "Methods with many parameters are hard to call and maintain."
		  
		  // Count ByRef parameters
		  Var byRefCount As Integer = CountOccurrencesInString(method.Parameters.Uppercase, "BYREF")
		  
		  If byRefCount > 3 Then
		    suggestion.Priority = "HIGH"
		    suggestion.Suggestions.Add("CRITICAL: " + byRefCount.ToString + " ByRef parameters detected - consider returning a result object instead")
		    suggestion.Suggestions.Add("Create a Result class to return multiple values")
		  End If
		  
		  suggestion.Suggestions.Add("Create a parameter object to group related parameters")
		  suggestion.Suggestions.Add("Example: Instead of DrawNode(x, y, width, height, color, label)")
		  suggestion.Suggestions.Add("         Use: DrawNode(nodeConfig As NodeConfiguration)")
		  
		  If method.ParameterCount > 7 Then
		    suggestion.Suggestions.Add("Consider using a Builder pattern for complex object construction")
		  End If
		  
		  method.RefactoringSuggestions.Add(suggestion)
		  
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub AnalyzeMissingErrorHandling(method As CodeElement)
		  // Private Sub AnalyzeMissingErrorHandling(method As CodeElement)
		  
		  Var suggestion As New RefactoringSuggestion(method, "ERROR_HANDLING", "HIGH")
		  suggestion.Title = "Missing Error Handling"
		  suggestion.Description = "This method performs risky operations without proper error handling."
		  
		  // Build list of risky operations
		  Var riskyOps() As String
		  For Each pattern As ErrorPattern In method.RiskyPatterns
		    riskyOps.Add(pattern.PatternType + " (" + pattern.RiskLevel + ")")
		  Next
		  
		  // Manually join the array
		  Var joinedOps As String = ""
		  For i As Integer = 0 To riskyOps.LastIndex
		    If i > 0 Then joinedOps = joinedOps + ", "
		    joinedOps = joinedOps + riskyOps(i)
		  Next
		  suggestion.Suggestions.Add("Add Try/Catch block to handle: " + joinedOps)
		  
		  
		  // Provide specific examples based on risk type
		  For Each pattern As ErrorPattern In method.RiskyPatterns
		    Select Case pattern.PatternType
		    Case "DATABASE"
		      suggestion.Suggestions.Add("Catch DatabaseException for SQL errors")
		    Case "FILE_IO"
		      suggestion.Suggestions.Add("Catch IOException for file access errors")
		    Case "NETWORK"
		      suggestion.Suggestions.Add("Catch SocketException or IOException for network errors")
		    Case "TYPE_CONVERSION"
		      suggestion.Suggestions.Add("Validate data before conversion or use Try/Catch")
		    End Select
		  Next
		  
		  // Show example code structure
		  suggestion.Suggestions.Add("")
		  suggestion.Suggestions.Add("Example structure:")
		  suggestion.Suggestions.Add("  Try")
		  suggestion.Suggestions.Add("    // Your risky operation here")
		  suggestion.Suggestions.Add("  Catch e As IOException")
		  suggestion.Suggestions.Add("    // Handle the error appropriately")
		  suggestion.Suggestions.Add("  End Try")
		  
		  method.RefactoringSuggestions.Add(suggestion)
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub AnalyzeRefactoringOpportunities()
		  // Public Sub AnalyzeRefactoringOpportunities()
		  Logger.Log("=== Starting Refactoring Analysis ===")
		  
		  Var methods() As CodeElement = GetMethodElements()
		  
		  For Each method As CodeElement In methods
		    // Skip if no code
		    If method.Code.Trim = "" Then Continue
		    
		    // Calculate LOC if not already done
		    If method.LinesOfCode = 0 Then
		      call method.CalculateLinesOfCode()
		    End If
		    
		    // Analyze complexity
		    If method.CyclomaticComplexity > 10 Then
		      AnalyzeHighComplexity(method)
		    End If
		    
		    // Analyze length
		    If method.LinesOfCode > 50 Then
		      AnalyzeLongMethod(method)
		    End If
		    
		    // Analyze parameters
		    If method.ParameterCount > 5 Then
		      AnalyzeManyParameters(method)
		    End If
		    
		    // Analyze error handling
		    If method.RiskyPatterns.Count > 0 Then
		      AnalyzeMissingErrorHandling(method)
		    End If
		    
		    // Analyze nesting depth
		    Var nestingDepth As Integer = CalculateNestingDepth(method.Code)
		    If nestingDepth > 3 Then
		      AnalyzeDeepNesting(method, nestingDepth)
		    End If
		  Next
		  
		  Logger.Log("=== Refactoring Analysis Complete ===")
		  
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub BuildRelationships(projectFolder As FolderItem)
		  // Scan all files again to find relationships between elements
		  ScanForRelationships()
		  
		  Logger.Log("=== BuildRelationships STARTED ===")
		  // Build parent-child relationships
		  For Each element As CodeElement In mElements
		    If element.ElementType = "METHOD" Or element.ElementType = "PROPERTY" Or element.ElementType = "VARIABLE" Then
		      // Find parent class or module
		      Var parentPath As String = ""
		      If element.FullPath.Contains(".") Then
		        Var parts() As String = element.FullPath.Split(".")
		        If parts.Count >= 2 Then
		          // Get everything except the last part
		          For i As Integer = 0 To parts.Count - 2
		            If parentPath.Trim <> "" Then
		              parentPath = parentPath + "."
		            End If
		            parentPath = parentPath + parts(i)
		          Next
		          
		          // Find the parent element
		          If ElementLookup.HasKey(parentPath) Then
		            Var parentElement As CodeElement = ElementLookup.Value(parentPath)
		            element.Parent = parentElement
		            parentElement.Contains.Add(element)
		          End If
		        End If
		      End If
		    End If
		  Next
		  
		  // Check what we found
		  Var allElements() As CodeElement = GetAllElements()
		  Var methodsWithCalls As Integer = 0
		  Var totalCalls As Integer = 0
		  
		  For Each element As CodeElement In allElements
		    If element.ElementType = "METHOD" Then
		      If element.CallsTo.Count > 0 Then
		        methodsWithCalls = methodsWithCalls + 1
		        totalCalls = totalCalls + element.CallsTo.Count
		        Logger.Log("Method " + element.Name + " calls " + element.CallsTo.Count.ToString + " other methods")
		      End If
		    End If
		  Next
		  
		  Var methodsStr As String = methodsWithCalls.ToString
		  Var callsStr As String = totalCalls.ToString
		  Logger.Log("Methods with calls: " + methodsStr)
		  Logger.Log("Total calls: " + callsStr)
		  Logger.Log("=== BuildRelationships COMPLETED ===")
		  
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function CalculateMethodComplexity(method As CodeElement) As Integer
		  // Private Function CalculateMethodComplexity(method As CodeElement) As Integer
		  ' Calculate cyclomatic complexity for a method
		  
		  Var complexity As Integer = 1
		  Var upperCode As String = method.Code.Uppercase
		  
		  ' Decision points
		  complexity = complexity + CountOccurrencesInString(upperCode, " IF ")
		  complexity = complexity + CountOccurrencesInString(upperCode, EndOfLine + "IF ")
		  complexity = complexity + CountOccurrencesInString(upperCode, "ELSEIF ")
		  complexity = complexity + CountOccurrencesInString(upperCode, " FOR ")
		  complexity = complexity + CountOccurrencesInString(upperCode, EndOfLine + "FOR ")
		  complexity = complexity + CountOccurrencesInString(upperCode, " WHILE ")
		  complexity = complexity + CountOccurrencesInString(upperCode, EndOfLine + "WHILE ")
		  complexity = complexity + CountOccurrencesInString(upperCode, " DO ")
		  complexity = complexity + CountOccurrencesInString(upperCode, EndOfLine + "DO ")
		  complexity = complexity + CountOccurrencesInString(upperCode, " CASE ")
		  complexity = complexity + CountOccurrencesInString(upperCode, EndOfLine + "CASE ")
		  complexity = complexity + CountOccurrencesInString(upperCode, " AND ")
		  complexity = complexity + CountOccurrencesInString(upperCode, " OR ")
		  
		  Return complexity
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function CalculateNestingDepth(code As String) As Integer
		  // Private Function CalculateNestingDepth(code As String) As Integer
		  Var lines() As String = code.Split(EndOfLine)
		  Var maxDepth As Integer = 0
		  Var currentDepth As Integer = 0
		  
		  For Each line As String In lines
		    Var trimmed As String = line.Trim.Uppercase
		    
		    // Increase depth for block starts
		    If trimmed.BeginsWith("IF ") Or trimmed.BeginsWith("FOR ") Or _
		      trimmed.BeginsWith("WHILE ") Or trimmed.BeginsWith("SELECT ") Or _
		      trimmed.BeginsWith("TRY") Then
		      currentDepth = currentDepth + 1
		      maxDepth = Max(maxDepth, currentDepth)
		    End If
		    
		    // Decrease depth for block ends
		    If trimmed.BeginsWith("END IF") Or trimmed.BeginsWith("NEXT") Or _
		      trimmed.BeginsWith("WEND") Or trimmed.BeginsWith("END SELECT") Or _
		      trimmed.BeginsWith("END TRY") Then
		      currentDepth = currentDepth - 1
		    End If
		  Next
		  
		  Return maxDepth
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function RegExEscape(s As String) As String
		  // Escape regex metacharacters so an identifier name can be safely embedded
		  // in a SearchPattern. Xojo identifiers are normally just letters, digits, and
		  // underscores, but this guards against any stray characters reaching here.
		  Var specials() As String = Array("\", ".", "^", "$", "*", "+", "?", "(", ")", "[", "]", "{", "}", "|", "/")
		  Var result As String = s
		  For Each ch As String In specials
		    result = result.ReplaceAll(ch, "\" + ch)
		  Next
		  Return result
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function CalculateQualityScore() As QualityScore
		  //Function CalculateQualityScore() As QualityScore
		  ' Calculate comprehensive quality score for the project
		  
		  Var score As New QualityScore
		  
		  Var allMethods() As CodeElement = GetMethodElements()
		  
		  If allMethods.Count = 0 Then
		    ' No methods to analyze
		    score.OverallScore = 0
		    score.Grade = "N/A"
		    Return score
		  End If
		  
		  ' ==============================================
		  ' 1. ERROR HANDLING COVERAGE (30%)
		  ' ==============================================
		  Var methodsWithRiskyOps As Integer = 0
		  Var methodsWithErrorHandling As Integer = 0
		  
		  For Each method As CodeElement In allMethods
		    ' Check if method has risky operations
		    Var hasRiskyOps As Boolean = False
		    Var code As String = CleanCodeForAnalysis(method.Code).Uppercase
		    
		    ' Database operations
		    If code.IndexOf("DATABASE") >= 0 Or code.IndexOf("RECORDSET") >= 0 Or _
		      code.IndexOf("SQL") >= 0 Or code.IndexOf("QUERY") >= 0 Then
		      hasRiskyOps = True
		    End If
		    
		    ' File operations
		    If code.IndexOf("FOLDERITEM") >= 0 Or code.IndexOf("TEXTINPUTSTREAM") >= 0 Or _
		      code.IndexOf("TEXTOUTPUTSTREAM") >= 0 Or code.IndexOf("BINARYSTREAM") >= 0 Then
		      hasRiskyOps = True
		    End If
		    
		    ' Network operations
		    If code.IndexOf("URLCONNECTION") >= 0 Or code.IndexOf("SOCKET") >= 0 Or _
		      code.IndexOf("HTTP") >= 0 Then
		      hasRiskyOps = True
		    End If
		    
		    ' Type conversions
		    If code.IndexOf("CTYPE(") >= 0 Then
		      hasRiskyOps = True
		    End If
		    
		    If hasRiskyOps Then
		      methodsWithRiskyOps = methodsWithRiskyOps + 1
		      
		      ' Check if it has error handling
		      If code.IndexOf("CATCH") >= 0 Then
		        methodsWithErrorHandling = methodsWithErrorHandling + 1
		      End If
		    End If
		  Next
		  
		  If methodsWithRiskyOps > 0 Then
		    score.ErrorHandlingCoverage = (methodsWithErrorHandling / methodsWithRiskyOps) * 100
		    score.ErrorHandlingScore = score.ErrorHandlingCoverage
		  Else
		    ' No risky operations found - perfect score
		    score.ErrorHandlingCoverage = 100
		    score.ErrorHandlingScore = 100
		  End If
		  
		  ' ==============================================
		  ' 2. AVERAGE COMPLEXITY (25%)
		  ' ==============================================
		  Var totalComplexity As Integer = 0
		  Var methodsWithCode As Integer = 0
		  
		  For Each method As CodeElement In allMethods
		    If method.Code.Trim <> "" Then
		      Var complexity As Integer = CalculateMethodComplexity(method)
		      totalComplexity = totalComplexity + complexity
		      methodsWithCode = methodsWithCode + 1
		    End If
		  Next
		  
		  If methodsWithCode > 0 Then
		    score.AverageComplexity = totalComplexity / methodsWithCode
		  Else
		    score.AverageComplexity = 0
		  End If
		  
		  ' Score complexity (lower is better)
		  ' Excellent: 1-10 = 100
		  ' Good: 11-15 = 80
		  ' Fair: 16-20 = 60
		  ' Poor: 21-30 = 40
		  ' Critical: 31+ = 20
		  If score.AverageComplexity <= 10 Then
		    score.ComplexityScore = 100
		  ElseIf score.AverageComplexity <= 15 Then
		    score.ComplexityScore = 100 - ((score.AverageComplexity - 10) * 4)
		  ElseIf score.AverageComplexity <= 20 Then
		    score.ComplexityScore = 80 - ((score.AverageComplexity - 15) * 4)
		  ElseIf score.AverageComplexity <= 30 Then
		    score.ComplexityScore = 60 - ((score.AverageComplexity - 20) * 2)
		  Else
		    score.ComplexityScore = 20
		  End If
		  
		  ' ==============================================
		  ' 3. CODE REUSE (LOW UNUSED CODE) (20%)
		  ' ==============================================
		  Var allElements() As CodeElement = GetAllElements()
		  Var unusedElements() As CodeElement = GetUnusedElements()
		  
		  If allElements.Count > 0 Then
		    score.UnusedPercentage = (unusedElements.Count / allElements.Count) * 100
		    score.CodeReuseScore = 100 - score.UnusedPercentage
		    
		    ' Ensure score doesn't go negative
		    If score.CodeReuseScore < 0 Then
		      score.CodeReuseScore = 0
		    End If
		  Else
		    score.UnusedPercentage = 0
		    score.CodeReuseScore = 100
		  End If
		  
		  ' ==============================================
		  ' 4. PARAMETER COMPLEXITY (15%)
		  ' ==============================================
		  Var totalParams As Integer = 0
		  Var totalOptionalParams As Integer = 0
		  Var methodsWithManyParams As Integer = 0
		  
		  For Each method As CodeElement In allMethods
		    totalParams = totalParams + method.ParameterCount
		    totalOptionalParams = totalOptionalParams + method.OptionalParameterCount
		    
		    If method.ParameterCount > 5 Then
		      methodsWithManyParams = methodsWithManyParams + 1
		    End If
		  Next
		  
		  If allMethods.Count > 0 Then
		    score.AverageParameters = totalParams / allMethods.Count
		  Else
		    score.AverageParameters = 0
		  End If
		  
		  ' Score parameters (lower is better)
		  ' Excellent: 0-2 avg = 100
		  ' Good: 2-3 avg = 85
		  ' Fair: 3-4 avg = 70
		  ' Poor: 4-5 avg = 50
		  ' Critical: 5+ avg = 30
		  If score.AverageParameters <= 2 Then
		    score.ParameterScore = 100
		  ElseIf score.AverageParameters <= 3 Then
		    score.ParameterScore = 100 - ((score.AverageParameters - 2) * 15)
		  ElseIf score.AverageParameters <= 4 Then
		    score.ParameterScore = 85 - ((score.AverageParameters - 3) * 15)
		  ElseIf score.AverageParameters <= 5 Then
		    score.ParameterScore = 70 - ((score.AverageParameters - 4) * 20)
		  Else
		    score.ParameterScore = 30
		  End If
		  
		  ' Penalty for methods with too many parameters
		  If allMethods.Count > 0 Then
		    Var excessiveParamPenalty As Double = (methodsWithManyParams / allMethods.Count) * 30
		    score.ParameterScore = score.ParameterScore - excessiveParamPenalty
		    If score.ParameterScore < 0 Then
		      score.ParameterScore = 0
		    End If
		  End If
		  
		  ' ==============================================
		  ' 5. DOCUMENTATION COVERAGE (10%)
		  ' ==============================================
		  Var methodsWithDocs As Integer = 0
		  
		  For Each method As CodeElement In allMethods
		    If method.Code.Trim <> "" Then
		      Var code As String = method.Code
		      
		      ' Look for comment markers at the beginning of the method
		      ' This is a simple heuristic
		      Var lines() As String = code.Split(EndOfLine)
		      Var hasComment As Boolean = False
		      
		      For Each line As String In lines
		        Var trimmed As String = line.Trim
		        
		        ' Check for comment line
		        If trimmed.BeginsWith("'") Or trimmed.BeginsWith("//") Then
		          hasComment = True
		          Exit For
		        End If
		        
		        ' If we hit actual code, stop looking
		        If trimmed <> "" And Not trimmed.BeginsWith("'") And Not trimmed.BeginsWith("//") Then
		          Exit For
		        End If
		      Next
		      
		      If hasComment Then
		        methodsWithDocs = methodsWithDocs + 1
		      End If
		    End If
		  Next
		  
		  If allMethods.Count > 0 Then
		    score.DocumentationCoverage = (methodsWithDocs / allMethods.Count) * 100
		    score.DocumentationScore = score.DocumentationCoverage
		  Else
		    score.DocumentationCoverage = 0
		    score.DocumentationScore = 0
		  End If
		  
		  ' ==============================================
		  ' CALCULATE OVERALL SCORE (WEIGHTED)
		  ' ==============================================
		  score.OverallScore = _
		  (score.ErrorHandlingScore * 0.30) + _
		  (score.ComplexityScore * 0.25) + _
		  (score.CodeReuseScore * 0.20) + _
		  (score.ParameterScore * 0.15) + _
		  (score.DocumentationScore * 0.10)
		  
		  ' Assign grade
		  If score.OverallScore >= 90 Then
		    score.Grade = "A+"
		  ElseIf score.OverallScore >= 85 Then
		    score.Grade = "A"
		  ElseIf score.OverallScore >= 80 Then
		    score.Grade = "A-"
		  ElseIf score.OverallScore >= 75 Then
		    score.Grade = "B+"
		  ElseIf score.OverallScore >= 70 Then
		    score.Grade = "B"
		  ElseIf score.OverallScore >= 65 Then
		    score.Grade = "B-"
		  ElseIf score.OverallScore >= 60 Then
		    score.Grade = "C+"
		  ElseIf score.OverallScore >= 55 Then
		    score.Grade = "C"
		  ElseIf score.OverallScore >= 50 Then
		    score.Grade = "C-"
		  ElseIf score.OverallScore >= 45 Then
		    score.Grade = "D+"
		  ElseIf score.OverallScore >= 40 Then
		    score.Grade = "D"
		  Else
		    score.Grade = "F"
		  End If
		  
		  Return score
		  
		  
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function CheckForDuplicates() As String
		  // Find elements with the same name but different full paths
		  Var nameCount As New Dictionary
		  Var report As String = ""
		  
		  // Count occurrences of each name
		  Var allElements() As CodeElement = GetAllElements()
		  For Each element As CodeElement In allElements
		    Var name As String = element.Name
		    If nameCount.HasKey(name) Then
		      Var count As Integer = nameCount.Value(name)
		      nameCount.Value(name) = count + 1
		    Else
		      nameCount.Value(name) = 1
		    End If
		  Next
		  
		  // Report duplicates
		  For Each element As CodeElement In allElements
		    Var name As String = element.Name
		    Var count As Integer = nameCount.Value(name)
		    If count > 1 Then
		      report = report + "Duplicate: " + name + " -> FullPath: " + element.FullPath + EndOfLine
		    End If
		  Next
		  
		  Return report
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function CleanCodeForAnalysis(content As String) As String
		  // Remove comments and strings to avoid false positives in code analysis
		  
		  // Remove string literals first (so // or ' inside a string isn't mistaken for a comment)
		  Var rx0 As New RegEx
		  rx0.Options.ReplaceAllMatches = True
		  rx0.SearchPattern = Chr(34) + ".*?" + Chr(34)
		  rx0.ReplacementPattern = ""
		  Var cleanedText As String = rx0.Replace(content)
		  
		  // Remove // line comments (the dominant Xojo comment style, including the
		  // "// Public Sub ClassName.MethodName(...)" headers CodeParser stores at the
		  // top of every method's Code property)
		  Var rx1 As New RegEx
		  rx1.Options.ReplaceAllMatches = True
		  rx1.SearchPattern = "//[^\r\n]*"
		  rx1.ReplacementPattern = ""
		  cleanedText = rx1.Replace(cleanedText)
		  
		  // Remove ' line comments
		  Var rx2 As New RegEx
		  rx2.Options.ReplaceAllMatches = True
		  rx2.SearchPattern = "'[^\r\n]*"
		  rx2.ReplacementPattern = ""
		  cleanedText = rx2.Replace(cleanedText)
		  
		  Return cleanedText
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub CollectCallChain(element As CodeElement, ByRef chain() As CodeElement, visited As Dictionary, currentDepth As Integer, maxDepth As Integer)
		  If element = Nil Or currentDepth > maxDepth Then Return
		  
		  Var key As String = element.FullPath
		  If visited.HasKey(key) Then Return
		  
		  visited.Value(key) = True
		  chain.Add(element)
		  
		  For Each calledElement As CodeElement In element.CallsTo
		    CollectCallChain(calledElement, chain, visited, currentDepth + 1, maxDepth)
		  Next
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function CountOccurrencesInString(text As String, searchFor As String) As Integer
		  // Count occurrences of a substring in text
		  
		  Var count As Integer = 0
		  Var pos As Integer = 0
		  
		  Do
		    pos = text.IndexOf(pos, searchFor)
		    If pos >= 0 Then
		      count = count + 1
		      pos = pos + searchFor.Length
		    End If
		  Loop Until pos < 0
		  
		  Return count
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function DetectCodeSmells() As CodeSmell()
		  
		  // Function DetectCodeSmells() As CodeSmell()
		  ' Main method to detect all code smells
		  
		  Var smells() As CodeSmell
		  
		  Logger.Log("=== Starting Code Smell Detection ===")
		  
		  ' Detect each type of smell and add to array
		  Var temp() As CodeSmell
		  
		  temp = DetectGodClasses()
		  For Each smell As CodeSmell In temp
		    smells.Add(smell)
		  Next
		  
		  temp = DetectFeatureEnvy()
		  For Each smell As CodeSmell In temp
		    smells.Add(smell)
		  Next
		  
		  temp = DetectMagicNumbers()
		  For Each smell As CodeSmell In temp
		    smells.Add(smell)
		  Next
		  
		  temp = DetectLongParameterLists()
		  For Each smell As CodeSmell In temp
		    smells.Add(smell)
		  Next
		  
		  temp = DetectDeepNesting()
		  For Each smell As CodeSmell In temp
		    smells.Add(smell)
		  Next
		  
		  temp = DetectDeadCode()
		  For Each smell As CodeSmell In temp
		    smells.Add(smell)
		  Next
		  
		  temp = DetectShotgunSurgery()
		  For Each smell As CodeSmell In temp
		    smells.Add(smell)
		  Next
		  
		  Logger.Log("Total code smells detected: " + smells.Count.ToString)
		  
		  DetectedSmells = smells
		  Return smells
		  
		  
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DetectDatabaseOperations(code As String) As Boolean
		  // Detect database-related operations
		  
		  Var upperCode As String = code.Uppercase
		  
		  // Common Xojo database patterns
		  If upperCode.Contains("SQLSELECT") Then Return True
		  If upperCode.Contains("SQLEXECUTE") Then Return True
		  If upperCode.Contains(".SELECT(") Then Return True
		  If upperCode.Contains(".SELECTSQL") Then Return True
		  If upperCode.Contains(".EXECUTESQL") Then Return True
		  If upperCode.Contains("DATABASE.") Then Return True
		  If upperCode.Contains("RECORDSET") Then Return True
		  If upperCode.Contains(".PREPARE") Then Return True
		  If upperCode.Contains("PREPAREDSTATEMENT") Then Return True
		  If upperCode.Contains(".BIND(") Then Return True
		  
		  Return False
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function DetectDeadCode() As CodeSmell()
		  // Private Function DetectDeadCode() As CodeSmell()
		  Logger.Log("=== DETECTDEADCODE STARTED ===")
		  
		  Var allElements() As CodeElement = GetAllElements()
		  Var totalElements As String = allElements.Count.ToString
		  Logger.Log("Total elements to check: " + totalElements)
		  
		  Var codeSmells() As CodeSmell
		  
		  // Collect all code from all elements
		  Var allCode As String = ""
		  For Each element As CodeElement In allElements
		    Var codeCheck As String = element.Code.Trim
		    If codeCheck <> "" Then
		      allCode = allCode + element.Code + EndOfLine
		    End If
		  Next
		  
		  // Clean the code for analysis (remove comments and strings)
		  Var cleanedText As String = CleanCodeForAnalysis(allCode)
		  Var cleanedLength As String = cleanedText.Length.ToString
		  Logger.Log("Cleaned code length: " + cleanedLength + " characters")
		  
		  // Mark which elements are actually used
		  Logger.Log("About to call MarkUsedElements...")
		  MarkUsedElements(cleanedText, allElements)
		  Logger.Log("MarkUsedElements completed")
		  
		  // Count unused elements
		  Var unusedCount As Integer = 0
		  For Each element As CodeElement In allElements
		    If Not element.IsUsed Then
		      unusedCount = unusedCount + 1
		      Var logMsg As String = "UNUSED: " + element.FullPath + " (Type: " + element.ElementType + ")"
		      Logger.Log(logMsg)
		    End If
		  Next
		  
		  Var unusedStr As String = unusedCount.ToString
		  Logger.Log("Total unused elements: " + unusedStr)
		  
		  // Find unused elements and create code smells
		  For Each element As CodeElement In allElements
		    If Not element.IsUsed Then
		      Var smell As New CodeSmell
		      smell.SmellType = "Dead Code"
		      smell.Severity = "Medium"
		      smell.MethodName = element.FullPath
		      Var descPart1 As String = "Unused " + element.ElementType.Lowercase
		      Var descPart2 As String = ": " + element.Name
		      smell.Description = descPart1 + descPart2
		      smell.LineNumber = 0
		      codeSmells.Add(smell)
		    End If
		  Next
		  
		  Logger.Log("=== DETECTDEADCODE COMPLETED ===")
		  Return codeSmells
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DetectDeepNesting() As CodeSmell()
		  // Private Function DetectDeepNesting() As CodeSmell()
		  ' Detect deeply nested code
		  
		  Var smells() As CodeSmell
		  Var methods() As CodeElement = GetMethodElements()
		  
		  For Each method As CodeElement In methods
		    If method.Code.Trim = "" Then Continue
		    
		    Var maxDepth As Integer = CalculateNestingDepth(method.Code)
		    
		    If maxDepth >= 4 Then
		      Var smell As New CodeSmell
		      smell.SmellType = "Deep Nesting"
		      
		      If maxDepth >= 6 Then
		        smell.Severity = "CRITICAL"
		      ElseIf maxDepth >= 5 Then
		        smell.Severity = "HIGH"
		      Else
		        smell.Severity = "MEDIUM"
		      End If
		      
		      smell.Element = method
		      smell.Description = "Method has " + maxDepth.ToString + " levels of nesting"
		      smell.Details = "Deep nesting makes code hard to understand"
		      smell.Recommendation = "Use guard clauses and extract nested logic into methods"
		      smell.MetricValue = maxDepth
		      smells.Add(smell)
		    End If
		  Next
		  
		  Return smells
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DetectFeatureEnvy() As CodeSmell()
		  
		  // Private Function DetectFeatureEnvy() As CodeSmell()
		  ' Detect Feature Envy (methods that use other classes more than their own)
		  
		  Var smells() As CodeSmell
		  Var methods() As CodeElement = GetMethodElements()
		  
		  For Each method As CodeElement In methods
		    If method.Code.Trim = "" Then Continue
		    
		    ' Determine the method's class
		    Var methodClass As String = ""
		    Var parts() As String = method.FullPath.Split(".")
		    If parts.Count >= 2 Then
		      methodClass = parts(parts.Count - 2)
		    End If
		    
		    If methodClass = "" Then Continue
		    
		    Var code As String = method.Code
		    Var ownClassReferences As Integer = 0
		    Var otherClassReferences As Integer = 0
		    
		    ' Count "Self." references (own class)
		    ownClassReferences = CountOccurrencesInString(code.Uppercase, "SELF.")
		    ownClassReferences = ownClassReferences + CountOccurrencesInString(code.Uppercase, "ME.")
		    
		    ' Count references to other class properties
		    Var lines() As String = code.Split(EndOfLine)
		    For Each line As String In lines
		      Var trimmed As String = line.Trim.Uppercase
		      
		      ' Skip comments
		      If trimmed.BeginsWith("'") Or trimmed.BeginsWith("//") Then Continue
		      
		      ' Look for dot notation (excluding Self/Me)
		      If trimmed.IndexOf(".") > 0 Then
		        If Not trimmed.Contains("SELF.") And Not trimmed.Contains("ME.") Then
		          ' Count occurrences of dot notation
		          Var dotCount As Integer = 0
		          For i As Integer = 0 To trimmed.Length - 1
		            If trimmed.Mid(i, 1) = "." Then
		              ' Check it's not a numeric decimal
		              If i > 0 And i < trimmed.Length - 1 Then
		                Var before As String = trimmed.Mid(i - 1, 1)
		                Var after As String = trimmed.Mid(i + 1, 1)
		                If Not (before >= "0" And before <= "9" And after >= "0" And after <= "9") Then
		                  dotCount = dotCount + 1
		                End If
		              End If
		            End If
		          Next
		          otherClassReferences = otherClassReferences + dotCount
		        End If
		      End If
		    Next
		    
		    ' Feature envy if uses other classes significantly more than own
		    If otherClassReferences > 10 And otherClassReferences > (ownClassReferences * 3) Then
		      Var smell As New CodeSmell
		      smell.SmellType = "Feature Envy"
		      smell.Severity = If(otherClassReferences > 20, "HIGH", "MEDIUM")
		      smell.Element = method
		      smell.Description = "Method uses other classes' data more than its own"
		      smell.Details = "Own class refs: " + ownClassReferences.ToString + ", Other class refs: " + otherClassReferences.ToString
		      smell.Recommendation = "Move this method to the class it interacts with most, or extract a new class"
		      smell.MetricValue = otherClassReferences
		      smells.Add(smell)
		      
		      Logger.Log("Feature Envy detected: " + method.FullPath)
		    End If
		  Next
		  
		  Return smells
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DetectFileOperations(code As String) As Boolean
		  // Detect file I/O operations
		  
		  Var upperCode As String = code.Uppercase
		  
		  // File operations
		  If upperCode.Contains("FOLDERITEM") Then Return True
		  If upperCode.Contains("TEXTINPUTSTREAM") Then Return True
		  If upperCode.Contains("TEXTOUTPUTSTREAM") Then Return True
		  If upperCode.Contains("BINARYSTREAM") Then Return True
		  If upperCode.Contains(".READ") And upperCode.Contains("FILE") Then Return True
		  If upperCode.Contains(".WRITE") And upperCode.Contains("FILE") Then Return True
		  If upperCode.Contains(".OPENASTEXT") Then Return True
		  If upperCode.Contains(".CREATEASTEXT") Then Return True
		  If upperCode.Contains(".DELETE") And upperCode.Contains("FILE") Then Return True
		  If upperCode.Contains(".COPY") And upperCode.Contains("FILE") Then Return True
		  If upperCode.Contains(".MOVE") And upperCode.Contains("FILE") Then Return True
		  
		  Return False
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DetectGodClasses() As CodeSmell()
		  //Private Function DetectGodClasses() As CodeSmell()
		  ' Detect God Classes (classes with too many responsibilities)
		  
		  Var smells() As CodeSmell
		  Var classes() As CodeElement = GetClassElements()
		  
		  For Each classElement As CodeElement In classes
		    Var methodCount As Integer = 0
		    Var totalLOC As Integer = 0
		    
		    ' Count methods in this class
		    Var allMethods() As CodeElement = GetMethodElements()
		    For Each method As CodeElement In allMethods
		      If method.FullPath.BeginsWith(classElement.FullPath + ".") Then
		        methodCount = methodCount + 1
		        totalLOC = totalLOC + method.LinesOfCode
		      End If
		    Next
		    
		    ' Check thresholds
		    Var isGodClass As Boolean = False
		    Var reason As String = ""
		    Var severity As String = ""
		    
		    If methodCount > 25 Then
		      isGodClass = True
		      reason = methodCount.ToString + " methods"
		      severity = "CRITICAL"
		    ElseIf methodCount > 15 Then
		      isGodClass = True
		      reason = methodCount.ToString + " methods"
		      severity = "HIGH"
		    ElseIf totalLOC > 1000 Then
		      isGodClass = True
		      reason = totalLOC.ToString + " lines of code"
		      severity = "CRITICAL"
		    ElseIf totalLOC > 500 Then
		      isGodClass = True
		      reason = totalLOC.ToString + " lines of code"
		      severity = "HIGH"
		    End If
		    
		    If isGodClass Then
		      Var smell As New CodeSmell
		      smell.SmellType = "God Class"
		      smell.Severity = severity
		      smell.Element = classElement
		      smell.Description = "Class has too many responsibilities (" + reason + ")"
		      smell.Details = "Methods: " + methodCount.ToString + ", LOC: " + totalLOC.ToString
		      smell.Recommendation = "Split into smaller, focused classes using Single Responsibility Principle"
		      smell.MetricValue = methodCount
		      smells.Add(smell)
		      
		      Logger.Log("God Class detected: " + classElement.FullPath + " (" + reason + ")")
		    End If
		  Next
		  
		  Return smells
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DetectLongParameterLists() As CodeSmell()
		  
		  // Private Function DetectLongParameterLists() As CodeSmell()
		  ' Detect methods with too many parameters
		  
		  Var smells() As CodeSmell
		  Var methods() As CodeElement = GetMethodElements()
		  
		  For Each method As CodeElement In methods
		    If method.ParameterCount > 5 Then
		      Var smell As New CodeSmell
		      smell.SmellType = "Long Parameter List"
		      
		      If method.ParameterCount >= 7 Then
		        smell.Severity = "HIGH"
		      Else
		        smell.Severity = "MEDIUM"
		      End If
		      
		      smell.Element = method
		      smell.Description = "Method has " + method.ParameterCount.ToString + " parameters"
		      smell.Details = "Parameters make methods hard to call and maintain"
		      smell.Recommendation = "Use parameter objects or builder pattern"
		      smell.MetricValue = method.ParameterCount
		      smells.Add(smell)
		    End If
		  Next
		  
		  Return smells
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DetectMagicNumbers() As CodeSmell()
		  
		  // Private Function DetectMagicNumbers() As CodeSmell()
		  ' Detect Magic Numbers (hardcoded numeric constants)
		  
		  Var smells() As CodeSmell
		  Var methods() As CodeElement = GetMethodElements()
		  
		  For Each method As CodeElement In methods
		    If method.Code.Trim = "" Then Continue
		    
		    Var code As String = method.Code
		    Var magicNumbers() As String
		    
		    ' Look for numeric literals in code
		    Var lines() As String = code.Split(EndOfLine)
		    For Each line As String In lines
		      Var trimmed As String = line.Trim
		      
		      ' Skip comments
		      If trimmed.BeginsWith("'") Or trimmed.BeginsWith("//") Then Continue
		      
		      ' Look for numbers in common patterns
		      If trimmed.Contains(" = ") Or trimmed.Contains(" < ") Or trimmed.Contains(" > ") Or _
		        trimmed.Contains(" + ") Or trimmed.Contains(" - ") Or trimmed.Contains(" * ") Or _
		        trimmed.Contains(" / ") Or trimmed.Contains("(") Or trimmed.Contains(",") Then
		        
		        ' Extract potential numbers
		        Var words() As String = trimmed.ReplaceAll(",", " ").ReplaceAll("(", " ").ReplaceAll(")", " ").Split(" ")
		        For Each word As String In words
		          word = word.Trim
		          
		          ' Check if it's a number
		          If word <> "" And IsNumeric(word) Then
		            Var num As Double
		            Try
		              num = Val(word)
		              
		              ' Skip common values
		              If num <> 0 And num <> 1 And num <> -1 And num <> 100 And _
		                num <> 2 And num <> 10 Then
		                ' Check if already in list
		                Var alreadyHave As Boolean = False
		                For Each existing As String In magicNumbers
		                  If existing = word Then
		                    alreadyHave = True
		                    Exit For
		                  End If
		                Next
		                
		                If Not alreadyHave Then
		                  magicNumbers.Add(word)
		                End If
		              End If
		            Catch
		              ' Not a valid number
		            End Try
		          End If
		        Next
		      End If
		    Next
		    
		    ' If significant magic numbers found, report it
		    If magicNumbers.Count >= 3 Then
		      Var smell As New CodeSmell
		      smell.SmellType = "Magic Numbers"
		      smell.Severity = If(magicNumbers.Count >= 5, "MEDIUM", "LOW")
		      smell.Element = method
		      smell.Description = "Method contains " + magicNumbers.Count.ToString + " magic numbers"
		      smell.Details = "Numbers: " + String.FromArray(magicNumbers, ", ")
		      smell.Recommendation = "Replace magic numbers with named constants"
		      smell.MetricValue = magicNumbers.Count
		      smells.Add(smell)
		      
		      Logger.Log("Magic Numbers detected in: " + method.FullPath)
		    End If
		  Next
		  
		  Return smells
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub DetectMethodCalls(code As String, callingMethod As CodeElement)
		  // Public Sub DetectMethodCalls(code As String, callingMethod As CodeElement)
		  Logger.Log("=== DetectMethodCalls DEBUG ===")
		  Logger.Log("Caller: " + callingMethod.Name)
		  Logger.Log("Code length: " + code.Length.ToString)
		  
		  If code.Trim = "" Then
		    Logger.Log("  Code is EMPTY!")
		    Return
		  End If
		  
		  // Strip comments and string literals first. CodeParser stores a leading
		  // "// Public Sub ClassName.MethodName(...)" header comment in every method's
		  // Code property, and without stripping it that header text matches this very
		  // method's own name (e.g. "Log(" inside "// Public Sub Logger.Log(message...)"),
		  // producing false self-referential call results.
		  Var cleanCode As String = CleanCodeForAnalysis(code)
		  
		  // Show first 200 chars of code
		  Var preview As String = cleanCode.Left(Min(200, cleanCode.Length))
		  Logger.Log("  Preview: " + preview)
		  
		  // Get all methods to check against
		  Var methods() As CodeElement = GetMethodElements()
		  
		  Var rx As New RegEx
		  rx.Options.CaseSensitive = False
		  
		  // Check all known methods to see if they're genuinely called in this code
		  For Each methodElement As CodeElement In methods
		    Var methodName As String = methodElement.Name
		    If methodName.Trim = "" Then Continue
		    
		    // A method heuristically "calling itself" via text search is almost always
		    // a false positive (its own name appearing in its own declaration, a log
		    // message, or a recursive-looking but unrelated comment) rather than real
		    // recursion, so we don't attempt to detect self-calls here at all.
		    If methodElement.FullPath = callingMethod.FullPath Then Continue
		    
		    Var foundCall As Boolean = False
		    
		    // Whole-identifier match: MethodName must be a complete word, optionally
		    // preceded by "." (for Class.MethodName / instance.MethodName calls) and
		    // optionally followed by "(" (calls) or AddressOf usage. \b prevents a
		    // short name like "id" or "Log" from matching inside longer identifiers.
		    rx.SearchPattern = "(?:\.|\b)" + RegExEscape(methodName) + "\s*\("
		    If rx.Search(cleanCode) <> Nil Then
		      foundCall = True
		    End If
		    
		    If Not foundCall Then
		      rx.SearchPattern = "AddressOf\s+" + RegExEscape(methodName) + "\b"
		      If rx.Search(cleanCode) <> Nil Then
		        foundCall = True
		      End If
		    End If
		    
		    // Paren-less calls: Xojo allows calling functions/subs without parentheses,
		    // e.g.  Var tool As String = ToolPath   or   Return ToolPath   or   Call DoThing
		    If Not foundCall Then
		      rx.SearchPattern = "(?:=|\breturn\b|\bcall\b|[+,(])\s*(?:\w+\.)?" + RegExEscape(methodName) + "\b"
		      If rx.Search(cleanCode) <> Nil Then
		        foundCall = True
		      End If
		    End If
		    
		    If Not foundCall Then
		      // Standalone statement: the method name alone on a line
		      rx.SearchPattern = "(?:^|[\r\n])[ \t]*(?:\w+\.)?" + RegExEscape(methodName) + "[ \t]*(?=[\r\n]|$)"
		      If rx.Search(cleanCode) <> Nil Then
		        foundCall = True
		      End If
		    End If
		    
		    If foundCall Then
		      // Create relationship if not already exists
		      Var alreadyLinked As Boolean = False
		      For Each existing As CodeElement In callingMethod.CallsTo
		        If existing.FullPath = methodElement.FullPath Then
		          alreadyLinked = True
		          Exit For
		        End If
		      Next
		      
		      If Not alreadyLinked Then
		        callingMethod.CallsTo.Add(methodElement)
		        methodElement.CalledBy.Add(callingMethod)
		        Logger.Log("  Relationship: " + callingMethod.Name + " calls " + methodElement.Name)
		      End If
		    End If
		  Next
		  
		  Logger.Log("  Detected " + callingMethod.CallsTo.Count.ToString + " calls")
		  If callingMethod.CallsTo.Count > 0 Then
		    For Each called As CodeElement In callingMethod.CallsTo
		      Logger.Log("    -> " + called.Name)
		    Next
		  End If
		  
		  
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DetectNetworkOperations(code As String) As Boolean
		  // Detect network-related operations
		  
		  Var upperCode As String = code.Uppercase
		  
		  // Network operations
		  If upperCode.Contains("URLCONNECTION") Then Return True
		  If upperCode.Contains("SOCKET") Then Return True
		  If upperCode.Contains("HTTPSOCKET") Then Return True
		  If upperCode.Contains("TCPSOCKET") Then Return True
		  If upperCode.Contains(".SEND") And upperCode.Contains("HTTP") Then Return True
		  If upperCode.Contains(".GET") And upperCode.Contains("HTTP") Then Return True
		  If upperCode.Contains(".POST") And upperCode.Contains("HTTP") Then Return True
		  If upperCode.Contains("XMLHTTPREQUEST") Then Return True
		  
		  Return False
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DetectShotgunSurgery() As CodeSmell()
		  // Private Function DetectShotgunSurgery() As CodeSmell()
		  ' Detect Shotgun Surgery (change in one method requires changes in many others)
		  
		  Var smells() As CodeSmell
		  Var methods() As CodeElement = GetMethodElements()
		  
		  For Each method As CodeElement In methods
		    ' Count how many different classes call this method
		    Var callingClasses() As String
		    
		    If method.CalledBy.Count > 10 Then
		      For Each caller As CodeElement In method.CalledBy
		        ' Extract class name from caller path
		        Var parts() As String = caller.FullPath.Split(".")
		        If parts.Count >= 2 Then
		          Var className As String = parts(parts.Count - 2)
		          
		          ' Check if already in list
		          Var alreadyHave As Boolean = False
		          For Each existing As String In callingClasses
		            If existing = className Then
		              alreadyHave = True
		              Exit For
		            End If
		          Next
		          
		          If Not alreadyHave Then
		            callingClasses.Add(className)
		          End If
		        End If
		      Next
		      
		      ' If called by many different classes, it's a shotgun surgery risk
		      If callingClasses.Count >= 5 Then
		        Var smell As New CodeSmell
		        smell.SmellType = "Shotgun Surgery Risk"
		        smell.Severity = If(callingClasses.Count >= 8, "HIGH", "MEDIUM")
		        smell.Element = method
		        smell.Description = "Called by " + method.CalledBy.Count.ToString + " methods across " + callingClasses.Count.ToString + " classes"
		        smell.Details = "Changes here require checking " + callingClasses.Count.ToString + " different classes"
		        smell.Recommendation = "Consider creating a facade or service class to centralize these calls"
		        smell.MetricValue = callingClasses.Count
		        smells.Add(smell)
		        
		        Logger.Log("Shotgun Surgery risk: " + method.FullPath)
		      End If
		    End If
		  Next
		  
		  Return smells
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DetectTryCatchBlocks(code As String) As Boolean
		  // Detect Try/Catch error handling. Caller passes code already cleaned of
		  // strings/comments, so a bare "CATCH" reliably indicates a real Catch statement.
		  Var upperCode As String = code.Uppercase
		  Return upperCode.Contains("CATCH")
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function DetectTypeConversions(code As String) As Boolean
		  // Detect type conversions that can actually raise. In API 2, Val/CDbl/.ToInteger/
		  // .ToDouble return defaults (no exception); only CType can raise (object cast),
		  // so that is all we flag - matching the quality scorer.
		  Var upperCode As String = code.Uppercase
		  Return upperCode.Contains("CTYPE(")
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function FindElementByFullPath(fullPath As String) As CodeElement
		  If ElementLookup.HasKey(fullPath) Then
		    Return ElementLookup.Value(fullPath)
		  End If
		  Return Nil
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function GetAllElements() As CodeElement()
		  // Public Function GetAllElements() As CodeElement()
		  Return AllElements
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function GetAverageParametersPerMethod() As Double
		  //Public Function GetAverageParametersPerMethod() As Double
		  Var methods() As CodeElement = GetMethodElements()
		  
		  If methods.Count = 0 Then
		    Return 0.0
		  End If
		  
		  Var totalParams As Integer = 0
		  For Each method As CodeElement In methods
		    totalParams = totalParams + method.ParameterCount
		  Next
		  
		  Return totalParams / methods.Count
		  
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function GetCallChain(startElement As CodeElement, maxDepth As Integer = 5) As CodeElement()
		  Var chain() As CodeElement
		  Var visited As New Dictionary
		  
		  CollectCallChain(startElement, chain, visited, 0, maxDepth)
		  
		  Return chain
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function GetClassElements() As CodeElement()
		  // Public Function GetClassElements() As CodeElement()
		  Return ClassElements
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function GetErrorHandlingStats() As Dictionary
		  // GetErrorHandlingStats() As Dicgtionary
		  // Calculate error handling statistics
		  
		  Var stats As New Dictionary
		  
		  Var totalMethods As Integer = 0
		  Var methodsWithTryCatch As Integer = 0
		  Var methodsWithRiskyPatterns As Integer = 0
		  Var highRiskCount As Integer = 0
		  Var mediumRiskCount As Integer = 0
		  
		  Var riskyMethods() As CodeElement
		  
		  For Each element As CodeElement In GetMethodElements()  
		    If element.Code.Trim = "" Then Continue
		    
		    totalMethods = totalMethods + 1
		    
		    If element.HasTryCatch Then
		      methodsWithTryCatch = methodsWithTryCatch + 1
		    End If
		    
		    If element.RiskyPatterns.Count > 0 Then
		      methodsWithRiskyPatterns = methodsWithRiskyPatterns + 1
		      riskyMethods.Add(element)
		      
		      For Each pattern As ErrorPattern In element.RiskyPatterns
		        If pattern.RiskLevel = "HIGH" Then
		          highRiskCount = highRiskCount + 1
		        ElseIf pattern.RiskLevel = "MEDIUM" Then
		          mediumRiskCount = mediumRiskCount + 1
		        End If
		      Next
		    End If
		  Next
		  
		  Var coveragePercent As Integer = 0
		  If totalMethods > 0 Then
		    coveragePercent = (methodsWithTryCatch * 100) \ totalMethods
		  End If
		  
		  stats.Value("totalMethods") = totalMethods
		  stats.Value("methodsWithTryCatch") = methodsWithTryCatch
		  stats.Value("methodsWithRiskyPatterns") = methodsWithRiskyPatterns
		  stats.Value("coveragePercent") = coveragePercent
		  stats.Value("highRiskCount") = highRiskCount
		  stats.Value("mediumRiskCount") = mediumRiskCount
		  stats.Value("riskyMethods") = riskyMethods
		  
		  Return stats
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function GetMaxParameters() As Integer
		  // Public Function GetMaxParameters() As Integer
		  Var methods() As CodeElement = GetMethodElements()
		  Var maxParams As Integer = 0
		  
		  For Each method As CodeElement In methods
		    If method.ParameterCount > maxParams Then
		      maxParams = method.ParameterCount
		    End If
		  Next
		  
		  Return maxParams
		  
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function GetMethodElements() As CodeElement()
		  // Public Function GetMethodElements() As CodeElement()
		  Return MethodElements
		
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function GetMethodsExceedingParameterThreshold(threshold As Integer) As Integer
		  Var methods() As CodeElement = GetMethodElements()
		  Var count As Integer = 0
		  
		  For Each method As CodeElement In methods
		    If method.ParameterCount > threshold Then
		      count = count + 1
		    End If
		  Next
		  
		  Return count
		  
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function GetMethodsWithHighParameterCount(threshold As Integer) As CodeElement()
		  // Public Function GetMethodsWithHighParameterCount(threshold As Integer) As CodeElement()
		  Var methods() As CodeElement = GetMethodElements()
		  Var highParamMethods() As CodeElement
		  
		  For Each method As CodeElement In methods
		    If method.ParameterCount > threshold Then
		      highParamMethods.Add(method)
		    End If
		  Next
		  
		  Return highParamMethods
		  
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function GetModuleElements() As CodeElement()
		  // Public Function GetModuleElements() As CodeElement()
		  Return ModuleElements
		
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function GetTotalOptionalParameters() As Integer
		  Var methods() As CodeElement = GetMethodElements()
		  Var totalOptional As Integer = 0
		  
		  For Each method As CodeElement In methods
		    totalOptional = totalOptional + method.OptionalParameterCount
		  Next
		  
		  Return totalOptional
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h0
		Function GetUnusedElements() As CodeElement()
		  // Public Function GetUnusedElements() As CodeElement()
		  Var unused() As CodeElement
		  
		  Var allElements() As CodeElement = GetAllElements()
		  
		  For Each element As CodeElement In allElements
		    If Not element.IsUsed Then
		      unused.Add(element)
		    End If
		  Next
		  
		  Return unused
		  
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function IsNumeric(value As String) As Boolean
		  // Private Function IsNumeric(value As String) As Boolean
		  ' Helper to check if a string is numeric
		  
		  If value.Trim = "" Then Return False
		  
		  Try
		    Var test As Double = Val(value)
		    Return True
		  Catch
		    Return False
		  End Try
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Function IsSystemMethod(methodName As String) As Boolean
  // Framework event/lifecycle methods invoked directly by the Xojo runtime.
  // Constructor/Destructor are handled separately (need "New ClassName" check).
  Var systemMethods() As String = Array("Open", "Close", _
  "Paint", "MouseDown", "MouseUp", "MouseDrag", "MouseMove", "MouseEnter", "MouseExit", _
  "KeyDown", "KeyUp", "GotFocus", "LostFocus", "EnableMenuItems", "MenuBarSelected", _
  "Activate", "Deactivate", "Resized", "Moved", "Opening", "Closing", _
  "Action", "Pressed", "ValueChanged", "TextChanged", "SelectionChanged", "DropObject", _
  "DragEnter", "DragExit", "DragOver", "DragWithin", _
  "UnhandledException", "NewDocument", "OpenDocument", "HandleURL")
  
  Return systemMethods.IndexOf(methodName) >= 0
		End Function
	#tag EndMethod

	#tag Method, Flags = &h21
		Private Sub MarkUsedElements(cleanedText As String, allElements() As CodeElement)
  Logger.Log("=== MARKUSEDELEMENTS STARTED ===")
  Logger.Log("Total elements to check: " + allElements.Count.ToString)
  Logger.Log("Cleaned text length: " + cleanedText.Length.ToString)
  
  Var rx As New RegEx
  rx.Options.CaseSensitive = False
  
  For Each element As CodeElement In allElements
    Var name As String = element.Name
    If name.Trim = "" Then Continue
    Var escapedName As String = RegExEscape(name)
    
    Select Case element.ElementType
    Case "METHOD"
      If IsSystemMethod(name) Then
        // Framework event/lifecycle handlers (Pressed, ValueChanged, Opening, etc.)
        // are invoked directly by the Xojo runtime, never by name in user source.
        // Always treat as used.
        element.IsUsed = True
        Logger.Log("Event handler (runtime-invoked, always used): " + element.FullPath)
        
      ElseIf name = "Constructor" Or name = "Destructor" Then
        // Constructors/Destructors are called via "New ClassName(...)" not by the
        // literal text "Constructor(". Mark as used if the owning class is instantiated.
        // FullPath is "Class.Constructor" or "Module.Class.Constructor" -- take the
        // second-to-last segment to get the owning class name.
        Var ownerClass As String = element.ParentClass
        If ownerClass.Trim = "" And element.FullPath.Contains(".") Then
          Var ownerParts() As String = element.FullPath.Split(".")
          Var lastIdx As Integer = ownerParts.Count - 1
          If lastIdx >= 1 Then
            ownerClass = ownerParts(lastIdx - 1)
          End If
        End If
        
        Var isCalled As Boolean = False
        If ownerClass.Trim <> "" Then
          rx.SearchPattern = "\bNew\s+" + RegExEscape(ownerClass) + "\b"
          isCalled = (rx.Search(cleanedText) <> Nil)
          If Not isCalled Then
            // Also check "As OwnerClass" for typed variables / parameters
            rx.SearchPattern = "\bAs\s+" + RegExEscape(ownerClass) + "\b"
            isCalled = (rx.Search(cleanedText) <> Nil)
          End If
        End If
        element.IsUsed = isCalled
        Logger.Log("Constructor " + element.FullPath + " -> owner=" + ownerClass + " used=" + isCalled.ToString)
        
      Else
        // Regular methods: whole-identifier match, optionally qualified
        // ("." + name) and followed by "(" for a real call
        rx.SearchPattern = "(?:\.|\b)" + escapedName + "\s*\("
        Var isCalled As Boolean = (rx.Search(cleanedText) <> Nil)
        
        If Not isCalled Then
          rx.SearchPattern = "AddressOf\s+" + escapedName + "\b"
          isCalled = (rx.Search(cleanedText) <> Nil)
        End If
        
        If Not isCalled Then
          // No-argument method call written without parentheses, e.g. "If obj.IsResolved Then"
          rx.SearchPattern = "\." + escapedName + "\b"
          isCalled = (rx.Search(cleanedText) <> Nil)
        End If
        
        If Not isCalled Then
          // Unqualified paren-less call, e.g. "Var tool As String = ToolPath",
          // "Return ToolPath", "Call DoThing", or as an operand: "+ ToolPath"
          rx.SearchPattern = "(?:=|\breturn\b|\bcall\b|[+,(])\s*" + escapedName + "\b"
          isCalled = (rx.Search(cleanedText) <> Nil)
        End If
        
        If Not isCalled Then
          // Standalone statement: the method name alone on a line
          rx.SearchPattern = "(?:^|[\r\n])[ \t]*" + escapedName + "[ \t]*(?=[\r\n]|$)"
          isCalled = (rx.Search(cleanedText) <> Nil)
        End If
        
        element.IsUsed = isCalled
      End If
      
    Case "CLASS"
      // App is always instantiated implicitly by the Xojo runtime.
      If name = "App" Then
        element.IsUsed = True
      Else
        rx.SearchPattern = "\bNew\s+" + escapedName + "\b"
        Var isCalled As Boolean = (rx.Search(cleanedText) <> Nil)
        
        If Not isCalled Then
          rx.SearchPattern = "\bAs\s+" + escapedName + "\b"
          isCalled = (rx.Search(cleanedText) <> Nil)
        End If
        
        If Not isCalled Then
          rx.SearchPattern = "\bInherits\s+" + escapedName + "\b"
          isCalled = (rx.Search(cleanedText) <> Nil)
        End If
        
        // A class containing framework event handlers is runtime-instantiated
        // even if no "New ClassName" appears in source (e.g. Window subclasses).
        If Not isCalled Then
          For Each candidate As CodeElement In allElements
            If candidate.ElementType = "METHOD" And IsSystemMethod(candidate.Name) And _
              candidate.FullPath.BeginsWith(name + ".") Then
              isCalled = True
              Exit For
            End If
          Next
        End If
        
        element.IsUsed = isCalled
      End If
      
    Case "MODULE"
      rx.SearchPattern = "\b" + escapedName + "\."
      element.IsUsed = (rx.Search(cleanedText) <> Nil)
      
    Case "PROPERTY", "VARIABLE"
      rx.SearchPattern = "\." + escapedName + "\b"
      Var isCalled As Boolean = (rx.Search(cleanedText) <> Nil)
      
      If Not isCalled Then
        rx.SearchPattern = "\b" + escapedName + "\s*="
        isCalled = (rx.Search(cleanedText) <> Nil)
      End If
      
      If Not isCalled Then
        rx.SearchPattern = "\b" + escapedName + "\b"
        isCalled = (rx.Search(cleanedText) <> Nil)
      End If
      
      element.IsUsed = isCalled
    End Select
  Next
  
  Logger.Log("=== MARKUSEDELEMENTS COMPLETED ===")
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub ScanForRelationships()
		  // Public Sub ScanForRelationships()
		  Logger.Log("=== ScanForRelationships: Analyzing method calls ===")
		  
		  // Get all methods that have been collected
		  Var methods() As CodeElement = GetMethodElements()
		  
		  Logger.Log("Found " + methods.Count.ToString + " methods to analyze for call relationships")
		  
		  // For each method with code, detect what it calls
		  Var methodsWithCode As Integer = 0
		  For Each method As CodeElement In methods
		    If method.Code.Trim <> "" Then
		      methodsWithCode = methodsWithCode + 1
		      DetectMethodCalls(method.Code, method)
		    End If
		  Next
		  
		  Logger.Log("Analyzed " + methodsWithCode.ToString + " methods with code")
		  Logger.Log("=== Relationship scan complete ===")
		  
		  
		End Sub
	#tag EndMethod

	#tag Method, Flags = &h0
		Sub ScanProject(projectFile As FolderItem)
		  Try
		  // Sub ScanProject(projectFile As FolderItem)
		  // projectFile is the .xojo_project manifest file (not a folder).
		  Logger.Log("=== ScanProject CALLED ===")
		  AllElements.RemoveAll
		  ClassElements.RemoveAll
		  MethodElements.RemoveAll
		  ModuleElements.RemoveAll
		  ElementLookup.RemoveAll
		  
		  If projectFile = Nil Or Not projectFile.Exists Then Return
		  
		  Var cp As New CodeParser
		  cp.ScanProjectForDeclarations(projectFile)
		  
		  Var parsed() As CodeElement = cp.GetAllElements()
		  For Each element As CodeElement In parsed
		    AllElements.Add(element)
		    ElementLookup.Value(element.FullPath) = element
		    Select Case element.ElementType
		    Case "CLASS", "INTERFACE"
		      ClassElements.Add(element)
		    Case "MODULE"
		      ModuleElements.Add(element)
		    Case "METHOD", "FUNCTION"
		      MethodElements.Add(element)
		    End Select
		  Next
		  
		  Catch e As RuntimeException
		    Logger.Log("ScanProject error: " + e.Message)
		  End Try
		End Sub
	#tag EndMethod


	#tag Property, Flags = &h0
		AllElements() As CodeElement
	#tag EndProperty

	#tag Property, Flags = &h0
		ClassElements() As CodeElement
	#tag EndProperty

	#tag Property, Flags = &h0
		DebugMode As Boolean = False
	#tag EndProperty

	#tag Property, Flags = &h0
		DetectedSmells() As CodeSmell
	#tag EndProperty

	#tag Property, Flags = &h0
		ElementLookup As Dictionary
	#tag EndProperty

	#tag Property, Flags = &h0
		mBareCatches() As String
	#tag EndProperty

	#tag Property, Flags = &h0
		mElements() As CodeElement
	#tag EndProperty

	#tag Property, Flags = &h0
		MethodElements() As CodeElement
	#tag EndProperty

	#tag Property, Flags = &h0
		mMissingErrorHandling() As String
	#tag EndProperty

	#tag Property, Flags = &h0
		ModuleElements() As CodeElement
	#tag EndProperty

	#tag Property, Flags = &h0
		mRiskyOperations() As String
	#tag EndProperty


	#tag Method, Flags = &h21
		Sub ScanFileForRelationships(item As FolderItem)
		  // Private Sub ScanFileForRelationships(item As FolderItem)
		  // Guard clauses - check if we can actually read this item
		  If item = Nil Then
		    Logger.Log("⚠️ ScanFileForRelationships: item is Nil")
		    Return
		  End If
		  
		  If Not item.Exists Then
		    Logger.Log("⚠️ ScanFileForRelationships: item does not exist")
		    Return
		  End If
		  
		  If item.IsFolder Then
		    Logger.Log("⚠️ ScanFileForRelationships: item is a folder, not a file: " + item.Name)
		    Return
		  End If
		  
		  // Only process Xojo source files
		  Var cp As New CodeParser
  If Not cp.IsXojoSourceFile(item) Then
		    Return
		  End If
		  
		  Try
		    Var tis As TextInputStream = TextInputStream.Open(item)
		    Var content As String = tis.ReadAll
		    tis.Close
		    
		    // Clean the code
		    Var cleanedText As String = CleanCodeForAnalysis(content)
		    
		    // Analyze for relationships
		    AnalyzeFileForRelationships(content)
		    
		    // Get all elements and mark them as used
		    Var allElements() As CodeElement = GetAllElements()
		    MarkUsedElements(cleanedText, allElements)
		    
		  Catch e As IOException
		    Logger.Log("❌ Error scanning file for relationships: " + item.Name + " - " + e.Message)
		  End Try
		  
		  
		  
		  
		  
		  '//Sub ScanFileForRelationships(item As FolderItem)
		  'Try
		  'Var tis As TextInputStream = TextInputStream.Open(item)
		  'Var content As String = tis.ReadAll
		  'tis.Close
		  '
		  '// Clean the code
		  'Var cleanedText As String = CleanCodeForAnalysis(content)
		  '
		  '// Analyze for relationships
		  'AnalyzeFileForRelationships(content)
		  '
		  '// Get all elements and mark them as used
		  'Var allElements() As CodeElement = GetAllElements()
		  'MarkUsedElements(cleanedText, allElements)
		  '
		  'Catch e As IOException
		  'Var errorMsg As String = "Error scanning file for relationships: " + item.Name
		  'Logger.Log(errorMsg)
		  'End Try
		  
		End Sub
	#tag EndMethod
	#tag ViewBehavior
		#tag ViewProperty
			Name="Name"
			Visible=true
			Group="ID"
			InitialValue=""
			Type="String"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="Index"
			Visible=true
			Group="ID"
			InitialValue="-2147483648"
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="Super"
			Visible=true
			Group="ID"
			InitialValue=""
			Type="String"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="Left"
			Visible=true
			Group="Position"
			InitialValue="0"
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="Top"
			Visible=true
			Group="Position"
			InitialValue="0"
			Type="Integer"
			EditorType=""
		#tag EndViewProperty
		#tag ViewProperty
			Name="DebugMode"
			Visible=false
			Group="Behavior"
			InitialValue="False"
			Type="Boolean"
			EditorType=""
		#tag EndViewProperty
	#tag EndViewBehavior
End Class
#tag EndClass
