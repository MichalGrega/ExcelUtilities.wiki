Module: [modStringFunctions](../../blob/main/Complete_Modules/modStringFunctions.bas)\
\
Function is a wrapper for [[Convert|Convert-Function]] function with **reversed** order.\
Returns an array of result of the conversion.
# Syntax
**ConvRev**(Number, *Dimensions)\
\
The **ConvRev** function syntax has these parts:
|Optional|Part|Type|Description|
|:--:|:---|:--|:--|
||_Number_|Long|Number to be converted|
||_*Dimensions_|ParamArray Variant|Variable number of arguments for conversion positions definitions. Also 2 dimensional array can be used as first item.|

# Remarks
Function is a wrapper for [[Convert|Convert-Function]] function which means it calls the [[Convert|Convert-Function]] with provided arguments and _Reversed_ argument set to _True_.

It is meant to make writing of the function easier by allowing variable number of parameters for conversion sections.

# Examples
The example converts number 15 to 3 positions 0 to 10, 0 to 12, 0 to 13.
```VBA
Dim Number As Long
Dim Result() As Variant

Number = 15

Result = ConvRev(Number, 10, 12, 13)  'Result holds an array (4, 1, 0)
```

Following example leverages the possibility to set also the lower bounds for conversion
```VBA
Dim Number As Long
Dim Result() As Variant

Number = 15

Result = ConvRev(Number, Array(5, 10), Array(6, 12), Array(4, 13)) 'Result holds an array (8, 8, 4)
```
You can also use 2 dimensional array
```VBA
Dim Number As Long
Dim Dimensions(2, 1) As Variant
Dim Result() As Variant

Number = 15

Dimensions(0, 0) = 5
Dimensions(0, 1) = 10

Dimensions(1, 0) = 6
Dimensions(1, 1) = 12

Dimensions(2, 0) = 4
Dimensions(2, 1) = 13


Result = ConvRev(Number, Dimensions) 'Result holds an array (8, 8, 4)
```

# Dependancies
* [[fCLng Function|fCLng-Function]]

# See Also
* [[Convert Function|Convert-Function]]
* [[Conv Function|Conv-Function]]