_(Edited 2022JUL05)_
_Release Information will be included here as releases become available_

![](https://github.com/lopperman/just-VBA/blob/main/Misc/vbaCopyRight.png)

VBA-CopyRight [Kanban Board](https://github.com/users/lopperman/projects/2) 

VBA-CopyRight [_just-VBA_ Common Modules](https://github.com/lopperman/just-VBA/tree/main/CopyRight/CommonImport)

VBA-CopyRight [_Exclusive Code_](https://github.com/lopperman/just-VBA/tree/main/CopyRight/CopyRightSrc)

***

# Copy Right - Introduction

There are daily questions, lots of of them, [here](https://www.reddit.com/r/vba/hot/) and [there](https://www.google.com/search?q=vba+copy+paste+site%3Astackoverflow.com) asking for help on how to 'Copy' and 'Paste' in Excel using VBA. My experience reading the questions and the answers that seem to be most common, is that the conventional method for Copying and Pasting in VBA uses patterns that originated from the Excel Macro Recorder, and are counter-intuitive and counter-productive to producing bug free performant copy-paste code. In other words, it appears there is an anti-pattern dominating these conversations, and therefore dominating VBA code.

I've been thinking a while about adding some advanced 'copy paste' functions (see RoadMap below). These will come in AFTER the 'standard' copy and paste library is completed and released, and will include references, examples, documentation, and interactive demos.

If you have questions or any suggestions for features in this library, please use the [just-VBA discussion board.](https://github.com/lopperman/just-VBA/discussions/1#discussion-4166784). 

If you're interested in collaborating on this project, please reach out today! You can also hit me up on [reddit](https://www.reddit.com/user/ITFuture). QA and Tech Writer help would also be appreciated.

***

# CopyRight - RoadMap

**Enable Creation of Data and Formats FROM a SOURCE, TO a TARGET**

## **COPY SOURCE** 
######  * A Single Area Range
######  * A Mutliple Area Range
######  * ListObject
######  * ListObject Column(s)

## **COPY TARGET**
######  * A Single Area Range
######  * A Mutliple Area Range
######  * ListObject
######  * New ListObject
######  * ListObject Column(s)
######  * New ListObject Column(s)
######  * Existing or New Worksheet
######  * Existing or New Workbook

## **COPY OPTIONS**

#### (SPECIAL)
######  * Locked Properties
######  * Merged Cells
######  * Remove 'Empty' Rows
######  * Remove 'Empty' Columns
######  * Convert Source To Unique - By Row
######  * Convert Source To Unique - By Column

#### (Format)
######  * Font Name
######  * Font Size
######  * Font Color
######  * Range Interior Color
######  * Range Borders
######  * Range Number Format

#### (Data)
######  * Convert Formulas to Source Values
######  * Apply User Defined Formula to Target
######  * Apply User Defined Formula to Target, Then Convert to Values

#### (ListObjects)
######  * Define Name of Target ListObject
######  * Convert Source Range to Target ListObject
######  * Append Or Replace Full
######  * Append Or Replace ListColumn(s) 

