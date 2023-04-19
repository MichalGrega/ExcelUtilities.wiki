Module: [modStringFunctions](../../blob/main/Complete_Modules/modStringFunctions.bas)\
\
Converts an input value to a [Long](https://learn.microsoft.com/en-us/office/vba/language/glossary/vbe-glossary#long-data-type) type **regardless of a decimal separator** and returns it.

# Syntax
**fClng**(Value)

The **fClng** function syntax has these parts:
|Part|Type|Description|
|:---|:---|:---|
|*Value*|**Variant**|value to be converted to the [Long](https://learn.microsoft.com/en-us/office/vba/language/glossary/vbe-glossary#long-data-type) type.|

# Remarks
**fCLng** function is used to convert numeric text to the long type **regardless** of decimal separator used. It assumes only one separator for the whole input value. It uses inbuilt VBA function [CLng](https://learn.microsoft.com/en-us/office/vba/language/concepts/getting-started/type-conversion-functions). It leverages that [CLng](https://learn.microsoft.com/en-us/office/vba/language/concepts/getting-started/type-conversion-functions) raises an error if different decimal separator than the set one is used and after the error is raised, "." decimal separator is replaced by "," and the conversion is attempted again. If still unsuccessful, an error is raised.

# Example
This example uses the **fCLng** function to convert a numeric text to a number of type [Long](https://learn.microsoft.com/en-us/office/vba/language/glossary/vbe-glossary#long-data-type).

```VBA
Dim InputText As String
Dim Result As Long  'Declare result of type Long

InputText = "1000.4567"

Result = fCLng(InputText)  'Returns 1000
```

# Dependancies
* No dependancies

# See Also
* [CLng](https://learn.microsoft.com/en-us/office/vba/language/concepts/getting-started/type-conversion-functions)