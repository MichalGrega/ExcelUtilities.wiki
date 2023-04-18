Function accepts an array that represents settings for the conversion, converts the number input accordingly and returns an array of results for each counter position.\
\
It can be also described as a counter that has set limits and bounds for each counter position like e.g. digital clock. Digital clock basically has 3 counter positions. From left to right there are 0 to 23 hours, 0 to 59 minutes, 0 to 59 seconds. If we want to convert e.g. 30 seconds to those hours, minutes and seconds, this means the first counter (from right) is used 30 times. The result then would be 0 hours, 0 minutes and 30 seconds. If we want to convert 3600 seconds then the result would be 1 hour, 0 minutes and 0 seconds.\
\
Function can also be used similarly to the number base conversion like decimal to binary with the right settings. The advantage is, that the base can vary from position to position. To convert decimal to binary, every position has 2 options: 0 and 1. So if you want to use **fConv** function to convert a decimal number to binary every position has 0 to 1 bounds.

# Syntax
\
**Convert**(InputArray, Number, [Reversed])\
\
The **Convert** function syntax has these parts:

|Optional|Part|Type|Description|
|:--:|:---|:--|:--|
||*InputArray*|**Variant**|Array that specifies settings for the conversion or counting. It can be:<br/><ul><li>1-Dimensional array - one item for every part/position of the conversion. Zero is used for each lower bound so the conversion/counter starts at 0 and ends at the item value. If you want to specify lower bound for some position use a one dimensional array of which first item will define the lower bound and the second item the upper bound.</li><li>2-Dimensional array - every item of the first dimension describes lower and upper bound for each part/position (first and second item of the second dimension). </li></ul>|
||*Number*|**Long**|Number to be converted or a number of cycles.|
|✔|*Reversed*|**Boolean**|Order in which the *Number* is converted. If True the order is from right to left (like dec to bin conversion). If False the order is from left to right.|