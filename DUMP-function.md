Module: [modStringFunctions](../../blob/main/Complete_Modules/modStringFunctions.bas)\
\
Function returns string with **recursively** serialized input variable. It accepts possibly anything.\
\
Function was written primarily to see the content of a Scripting.Dictionary object since in the Locals window only keys are shown but since a dictionary can hold anything as an item, this function also needs to serialize anything.\

# Syntax
**DUMP**(Variable[, LineBreaks, ShowArrayIndexes, Deepness])\
\
The **DUMP** function syntax has these parts:

|Optional|Part|Type|Description|
|:--:|:---|:--|:--|
||*Variable*|**Variant**|An input variable to be serialized/dumped|
|✔|*LineBreaks*|**Boolean**|If enabled, the output is spread to more lines. Usually one item is on one line.|
|✔|*ShowArrayIndexes*|**Boolean**|If enabled, array indexes are shown in the input in a form of d1.d2. ... .dn=>{item}.|
|✔|*Deepness*|**Integer**|Pads the output with tabs from left. Doesn't need to be used at all. It's here just to automatically keep track of recursion level.|

# Remarks
👍 **Function is recursive**. 🙌\
\
👍 **Array of any number of dimensions can be serialized**. 🙌\
\
The type of the variable, item etc. is identified by bracket: () for array, {} for dictionary, [] for collection.\
Strings are enclosed in quotes "like this".

There is an option to add/change properties of objects to be dumped. There is a _objects_ collection which items are arrays of object property names and object TypeNames as keys. Function checks if a TypeName is in the collection and then calls its properties from the associated array.

```VBA
With objects
    .Add Array("FirstIndex", "Length", "Value"), "IMAtch2"
End With
```

# Examples

Following example serializes a multidimensional array.
```VBA
Dim Numbers(4 To 6, 3 To 6, 7 To 9, 1 To 3) As Long
Randomize
For i = LBound(Numbers, 1) To UBound(Numbers, 1)
    For j = LBound(Numbers, 2) To UBound(Numbers, 2)
        For k = LBound(Numbers, 3) To UBound(Numbers, 3)
            For l = LBound(Numbers, 4) To UBound(Numbers, 4)
                Numbers(i, j, k, l) = Rnd() * 5000
            Next
        Next
    Next
Next

dumped = DUMP(Numbers) 'dumped holds ((((3279, 1693, 976), (1745, 2026, 3107), (26, 968, 1485)), ((4588, 2255, 516), (381, 1531, 1789), (2077, 1462, 2247)), ((4008, 3572, 3775), (1165, 936, 2988), (1172, 3285, 2886)), ((3453, 2084, 4883), (1346, 4564, 530), (460, 3121, 4966))), (((3386, 950, 726), (1181, 3902, 3169), (4023, 2685, 1463)), ((520, 3112, 3234), (2610, 4948, 2477), (3447, 3300, 139)), ((1368, 4630, 2427), (976, 450, 3857), (1585, 4242, 4686)), ((295, 1082, 572), (2485, 2784, 2209), (2656, 1086, 3667))), (((753, 4695, 3203), (3863, 1765, 3099), (4915, 4202, 575)), ((3446, 4805, 2996), (53, 3679, 4351), (4872, 4133, 3565)), ((4568, 849, 2571), (393, 3897, 4664), (1967, 933, 2348)), ((354, 3024, 4632), (1886, 1080, 4070), (3073, 3079, 4208))))
dumped_lb = DUMP(Numbers, True)
'dumped_lb with line breaks
'(
'  (
'    (
'      (988, 3022, 3631), 
'      (3857, 453, 3529), 
'      (1652, 2418, 3151)
'    ), 
'    (
'      (1544, 528, 3276), 
'      (4367, 2775, 3447), 
'      (932, 3414, 846)
'    ), 
'    (
'      (4851, 1119, 898), 
'      (497, 829, 4638), 
'      (2238, 2043, 753)
'    ), 
'    (
'      (2428, 2423, 2070), 
'      (176, 1900, 2037), 
'      (392, 4966, 4511)
'    )
'  ), 
'  (
'    (
'      (4518, 3256, 1698), 
'      (4594, 4679, 2791), 
'      (4297, 4439, 3467)
'    ), 
'    (
'      (2711, 1928, 614), 
'      (3985, 275, 3135), 
'      (1551, 3754, 4481)
'    ), 
'    (
'      (1232, 1368, 3229), 
'      (524, 944, 4952), 
'      (566, 501, 1300)
'    ), 
'    (
'      (4281, 2638, 357), 
'      (4769, 1010, 2296), 
'      (3097, 2653, 292)
'    )
'  ), 
'  (
'    (
'      (1891, 3233, 1730), 
'      (861, 3037, 2488), 
'      (2139, 1358, 2624)
'    ), 
'    (
'      (1752, 1527, 2907), 
'      (87, 4281, 435), 
'      (2948, 920, 154)
'    ), 
'    (
'      (3939, 313, 1445), 
'      (1975, 4544, 1551), 
'      (4822, 1822, 1321)
'    ), 
'    (
'      (3511, 3317, 4458), 
'      (299, 2168, 1820), 
'      (1777, 1107, 2700)
'    )
'  )
')
dumped_ind = DUMP(Numbers, True, True)
'dumped_ind with line breaks and array indexes
'(
'  4=>(
'    4.3=>(
'      4.3.7=>(4.3.7.1=>4361, 4.3.7.2=>637, 4.3.7.3=>2582), 
'      4.3.8=>(4.3.8.1=>1614, 4.3.8.2=>3356, 4.3.8.3=>1304), 
'      4.3.9=>(4.3.9.1=>3873, 4.3.9.2=>4114, 4.3.9.3=>2986)
'    ), 
'    4.4=>(
'      4.4.7=>(4.4.7.1=>2272, 4.4.7.2=>2641, 4.4.7.3=>4048), 
'      4.4.8=>(4.4.8.1=>725, 4.4.8.2=>2686, 4.4.8.3=>1759), 
'      4.4.9=>(4.4.9.1=>1853, 4.4.9.2=>3071, 4.4.9.3=>4608)
'    ), 
'    4.5=>(
'      4.5.7=>(4.5.7.1=>360, 4.5.7.2=>4203, 4.5.7.3=>2820), 
'      4.5.8=>(4.5.8.1=>1217, 4.5.8.2=>4217, 4.5.8.3=>2833), 
'      4.5.9=>(4.5.9.1=>2576, 4.5.9.2=>1262, 4.5.9.3=>2393)
'    ), 
'    4.6=>(
'      4.6.7=>(4.6.7.1=>4621, 4.6.7.2=>4518, 4.6.7.3=>4769), 
'      4.6.8=>(4.6.8.1=>125, 4.6.8.2=>2914, 4.6.8.3=>1416), 
'      4.6.9=>(4.6.9.1=>4990, 4.6.9.2=>2970, 4.6.9.3=>109)
'    )
'  ), 
'  5=>(
'    5.3=>(
'      5.3.7=>(5.3.7.1=>3896, 5.3.7.2=>1608, 5.3.7.3=>2191), 
'      5.3.8=>(5.3.8.1=>1475, 5.3.8.2=>3958, 5.3.8.3=>189), 
'      5.3.9=>(5.3.9.1=>1400, 5.3.9.2=>239, 5.3.9.3=>4737)
'    ), 
'    5.4=>(
'      5.4.7=>(5.4.7.1=>2887, 5.4.7.2=>4450, 5.4.7.3=>3909), 
'      5.4.8=>(5.4.8.1=>1523, 5.4.8.2=>395, 5.4.8.3=>4571), 
'      5.4.9=>(5.4.9.1=>1851, 5.4.9.2=>4025, 5.4.9.3=>152)
'    ), 
'    5.5=>(
'      5.5.7=>(5.5.7.1=>4767, 5.5.7.2=>4123, 5.5.7.3=>4886), 
'      5.5.8=>(5.5.8.1=>789, 5.5.8.2=>4449, 5.5.8.3=>1548), 
'      5.5.9=>(5.5.9.1=>4448, 5.5.9.2=>2839, 5.5.9.3=>2332)
'    ), 
'    5.6=>(
'      5.6.7=>(5.6.7.1=>2043, 5.6.7.2=>1772, 5.6.7.3=>687), 
'      5.6.8=>(5.6.8.1=>575, 5.6.8.2=>3200, 5.6.8.3=>1898), 
'      5.6.9=>(5.6.9.1=>775, 5.6.9.2=>168, 5.6.9.3=>1109)
'    )
'  ), 
'  6=>(
'    6.3=>(
'      6.3.7=>(6.3.7.1=>4364, 6.3.7.2=>1051, 6.3.7.3=>2573), 
'      6.3.8=>(6.3.8.1=>441, 6.3.8.2=>2969, 6.3.8.3=>1677), 
'      6.3.9=>(6.3.9.1=>2620, 6.3.9.2=>775, 6.3.9.3=>1792)
'    ), 
'    6.4=>(
'      6.4.7=>(6.4.7.1=>1979, 6.4.7.2=>2642, 6.4.7.3=>4174), 
'      6.4.8=>(6.4.8.1=>2457, 6.4.8.2=>3653, 6.4.8.3=>2866), 
'      6.4.9=>(6.4.9.1=>4014, 6.4.9.2=>2646, 6.4.9.3=>214)
'    ), 
'    6.5=>(
'      6.5.7=>(6.5.7.1=>3059, 6.5.7.2=>64, 6.5.7.3=>865), 
'      6.5.8=>(6.5.8.1=>2702, 6.5.8.2=>410, 6.5.8.3=>4812), 
'      6.5.9=>(6.5.9.1=>2462, 6.5.9.2=>1635, 6.5.9.3=>3680)
'    ), 
'    6.6=>(
'      6.6.7=>(6.6.7.1=>1043, 6.6.7.2=>1894, 6.6.7.3=>212), 
'      6.6.8=>(6.6.8.1=>3585, 6.6.8.2=>670, 6.6.8.3=>1236), 
'      6.6.9=>(6.6.9.1=>3765, 6.6.9.2=>4441, 6.6.9.3=>4810)
'    )
'  )
')
```

Following example shows how to dump multiple types of variables:
```VBA
With coll
    .Add 12
    .Add Err
    .Add Application.ActiveSheet
End With

With dict
    .Add "key1", "Item1"
    .Add 2, 256
    .Add "coll", coll
    .Add "array", Array(1, 2, "text")
End With

dumped = DUMP(dict, True)
' dumped holds:
'{
'  "key1": "Item1", 
'  2: 256, 
'  "coll": [
'      12, 
'      ErrObject, 
'      Worksheet, 
'    ], 
'  "array": (1, 2, "text"), 
'}
```

# Dependancies
* [NumberOfArrayDimensions Function](../../blob/main/Complete_Modules/modArraySupport.bas)
* [[Convert Function|Convert-Function]]

# See Also
* [[Convert Function|Convert-Function]]