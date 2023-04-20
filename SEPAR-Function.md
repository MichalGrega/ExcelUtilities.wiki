Module: [modStringFunctions](../blob/main/Complete_Modules/modStringFunctions.bas)\
\
Function is splits text into columns and rows based on separators.\
\
Very similar to [TEXTSPLIT](https://support.microsoft.com/en-us/office/textsplit-function-b1ca414e-4c21-4ca0-b1b7-bdecace8a6e7) function with the advantage that delimiters inside textual part identifiers are ignored. Text is then not split at every delimiter but only those that are not meant as a text.

# Syntax
**SEPAR**(Number, [ColumnDelimiter], [RowDelimiter], [TextSpecifier], [FunctionEvaluateStatement], [ValuePlaceholderForFunction], [OutputFormat], [HeaderRowNumber], [ColumnNumberForRowKey], [ForceEventsCompletion])\
\
The **SEPAR** function syntax has these parts:
|Part|Type|Description|
|:---|:--|:--|
|_Text_|String|Text to be split|
|_ColumndDelimiter_|String|String the specifies column border. Defaults to ";"|
|_RowDelimiter_|String|String that identifies end of a row/line. Defaults to _vbCrLf_. For unix text needs to be changed to _vbLf_|
|_TextSpecifier_|String|Part of the _Text_ enclosed by this string will be considered as a block of text and won't be split at that delimiter position.|
|_FunctionEvaluateStatement_|String|A string representation of a function that will be used for every value. It can be a function in a module. In this case it needs to be called e.g. "Module1.myFunction". The return value will be used in the output. It can also be a text representation of a worksheet function like "=TRIM({value})". The ValuePlaceholderForFunction (in this case "{value}" will be replaced by extracted values from the text.|
|_ValuePlaceholderForFunction_|String|A string used as a placeholder for an exctracted value in FunctionEvaluateStatement. Defaults to "{value}". It has to be present in the FunctionEvaluateStatement or the function won't be run.|
|_OutputFormat_|Integer|Specifies a returned output format of the function. Function can return a collection, dictionary or array. Value can be any integer. Defaults to 1001. Function returns for <ul><li>1001 - Collection</li><li>1002 - Dictionary</li><li>Any other integer - Array</li></ul>Custom constants from modConstants can be used i.e.: cARRAY, cCOLLECTION, cDICTIONARY. Since for dictionary all keys have to be created, it takes some time. If you value performance over dictionary structure, choose either array or collection output.|
|_HeaderRowNumber_|Long|Row index that is to be used as keys for items in a row. Only relevant when dictionary output is chosen. Defaults to 1. If set to less than 1, indexes of items are used.|
|_ColumnNumberForKey_|Long|Column index that holds keys for individual rows. Defaults to 0. If set to less than 1, indexes of rows are used.|
|_ForceEventsCompletion_|Boolean|If set to true, DoEvents command is executed after every item. It is helpful when you are trying to process a very long text and you want an option to stop/pause the script and prevent an "not responding" problem.|

# Remarks
Function can be used either from a cell or called from a VBA code. If used from cell it returns an array.

# Examples
Example with default output as collection.
```VBA
Dim text As String
Dim result As Variant

text = "'id';'first;_name''a';'last_name';'email';'gender';'ip_address'" & vbCrLf & _
        "'1';'155798128-0';'Christoforou';'rchristo;forou0@nymag.com';'Male';'186.89.47.1'" & vbCrLf & _
        "'2';'561597006-5';'';'meager1@devian;tart.com';'Male';'171.0.;172.166'"

Set result = SEPAR(text, , , "'")
'result holds a collection
' [
'     ["id", "first;_namea", "last_name", "email", "gender", "ip_address"],
'     ["1", "155798128-0", "Christoforou", "rchristo;forou0@nymag.com", "Male", "186.89.47.1"],
'     ["2", "561597006-5", "", "meager1@devian;tart.com", "Male", "171.0.;172.166"]
' ]
```

Output as dictionary with a function used.
```VBA
Dim text As String
Dim result As Variant

text = "'id';'first;_name''a';'last_name';'email';'gender';'ip_address'" & vbCrLf & _
        "'1';'155798128-0';'Christoforou';'rchristo;forou0@nymag.com';'Male';'186.89.47.1'" & vbCrLf & _
        "'2';'561597006-5';'';'meager1@devian;tart.com';'Male';'171.0.;172.166'"

Set result = SEPAR(text, , , "'", "=UPPER({value})", , 1002, 1, 1)
' result holds a dictionary:
'{
'  "1": {
'      "FIRST;_NAMEA": "155798128-0", 
'      "LAST_NAME": "CHRISTOFOROU", 
'      "EMAIL": "RCHRISTO;FOROU0@NYMAG.COM", 
'      "GENDER": "MALE", 
'      "IP_ADDRESS": "186.89.47.1", 
'     }, 
'  "2": {
'      "FIRST;_NAMEA": "561597006-5", 
'      "LAST_NAME": "", 
'      "EMAIL": "MEAGER1@DEVIAN;TART.COM", 
'      "GENDER": "MALE", 
'      "IP_ADDRESS": "171.0.;172.166", 
'     }, 
'}
```

# Dependancies
* None

# See Also
* None