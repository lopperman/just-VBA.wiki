_(Edited 2022JUL04)_
_Release Information will be included here as releases become available_

![](https://github.com/lopperman/just-VBA/blob/main/Misc/vbaCopyRight.png)

[View Project Information](https://github.com/users/lopperman/projects/2) 

***

# Copy Right - Introduction

There are questions, almost daily on the  [VBA subreddit r/VBA](https://www.reddit.com/r/vba/hot/) about copying and pasting in Excel.  It seems that these questions are mostly from people that are new to VBA who made a 'copy paste' Macro, and are now having problems modifying that macro (VBA code) to do other things.

Explicitly using `Copy, Paste, PasteSpecial` is extremely slow, and likely to introduce various unintended consequences when used on the `Range` object.

The questions keep on coming, the answers -- some good, some not so good -- keep coming, and I feel like that particular type of question has a solution. Bits and pieces of that solution have been posted again and again and yet the questions keep on coming. I hope that what i'm building here, the VBA 'CopyRight' Library, can be a source of knowledge and best practices for any VBA-related 'copy paste' questions, as well as provide some utilities that can simplify solving some complex issues that can be experiences when try to move Excel Range Data from one place to another.

If you have questions or any suggestions for features/options to include in this library, please use the [just-VBA discussion board.](https://github.com/lopperman/just-VBA/discussions/1#discussion-4166784)
***

# CopyRight - RoadMap

**Enable Creation of Data and Formats FROM a SOURCE, TO a TARGET**

* **SOURCE** _(May include 1 or more)_
  * A Single Area Range
  * A Mutliple Area Range
  * Locked Properties
  * Font Name
  * Font Size
  * Font Color
  * Range Interior Color
  * Range Borders
  * Range Number Format
  * Merge Formats

* **TARGETS** _(May include 1 or more)_
  * A Single Area Range
  * A Mutliple Area Range
  * Replace Data in a ListObject
  * Append Data To a ListObject
  * Replace Data in a ListObject Column
  * Append Data to a ListObject Column
  * Existing or New Worksheet
  * Existing or New Workbook

* **Additional Options**
  * Remove 'Empty' Rows
  * Remove 'Empty' Columns
  * Convert Formulas to Source Values
  * Apply User Defined Formula to Target
  * Apply User Defined Formula to Target, Then Convert to Values
  * Define Name of Target ListObject
  * Convert Source Range to Target ListObject
  * Convert Source To Unique - By Row
  * Convert Source To Unique - By Column




</body>

</html>




