Function accepts an array that represents settings for the conversion, converts the number input accordingly and returns an array of results for each counter position.\
\
It can be also described as a counter that has set limits and bounds for each counter position like e.g. digital clock. Digital clock basically has 3 counter positions. From left to right there are 0 to 23 hours, 0 to 59 minutes, 0 to 59 seconds. If we want to convert e.g. 30 seconds to those hours, minutes and seconds, this means the first counter (from right) is used 30 times. The result then would be 0 hours, 0 minutes and 30 seconds. If we want to convert 3600 seconds then the result would be 1 hour, 0 minutes and 0 seconds.\
\
Function can also be used similarly to the number base conversion like decimal to binary with the right settings. The advantage is, that the base can vary from position to position. To convert decimal to binary, every position has 2 options: 0 and 1. So if you want to use **fConv** function to convert a decimal number to binary every position has 0 to 1 bounds.

# Syntax
**Convert**(InputArray, Number, [Reversed])\
\
The **Convert** function syntax has these parts:

|Optional|Part|Type|Description|
|:--:|:---|:--|:--|
||*InputArray*|**Variant**|Array that specifies settings for the conversion or counting. It can be:<br/><ul><li>1-Dimensional array - one item for every part/position of the conversion. Zero is used for each lower bound so the conversion/counter starts at 0 and ends at the item value. If you want to specify lower bound for some position use a one dimensional array of which first item will define the lower bound and the second item the upper bound.</li><li>2-Dimensional array - every item of the first dimension describes lower and upper bound for each part/position (first and second item of the second dimension). </li></ul>|
||*Number*|**Long**|Number to be converted or a number of cycles.|
|✔|*Reversed*|**Boolean**|Order in which the *Number* is converted. If True the order is from right to left (like dec to bin conversion). If False the order is from left to right.|

# Remarks
❗ The function raises an Error if the *Number* is greater than the settings allow.\
\
❗ If the *InputArray* contains a 2 dimensional array as its first item, this 2 dimensional array is used for settings and the rest of the *InputArray* is ignored.


As mentioned in the description, this function is used for conversion of a number to variable bases. If a decimal number is converted to binary, the base is constant and it is 2 with possible values 0 and 1. So if we convert 3 to binary the result is 11. We can do this with this function also see [Examples](#Examples).

One use case, the seconds to seconds, minutes and hours conversion, is mentioned in the description. The second use case and the reason this function was created is to index items in a multidimensional array. If you traverse a multidimensional array (including more than 2 dimension) without knowing the number of dimensions with for each loop, the loop starts with the first dimension of the array. After that the second dimension index is increased and the first dimension is traversed again and so on. For 3 dimensional array with dimension bounds 3 to 5, 1 to 2, 6 to 9 the indexes would look like this:
1. 3.1.6
1. 4.1.6
1. 5.1.6
1. 3.2.6
1. 4.2.6
1. 5.2.6
1. 3.1.7
1. 4.1.7
1. 5.1.7
1. 3.2.7
1. 4.2.7
1. 5.2.7
1. 3.1.8
1. 4.1.8
1. 5.1.8
1. 3.2.8
1. 4.2.8
1. 5.2.8
1. 3.1.9
1. 4.1.9
1. 5.1.9
1. 3.2.9
1. 4.2.9
1. 5.2.9

So if you want to get an index of an item here, you use **Convert** function to convert the item position into its coordinates/indexes.
