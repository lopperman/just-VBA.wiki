_(Edited 2022JUL04)_
_Release Information will be included here as releases become available_
***
### Copy Right - Introduction
***
There are questions, almost daily on the  [VBA subreddit](https://www.reddit.com/r/vba/hot/) about copying and pasting in Excel.  It seems that these questions are mostly from people that are new to VBA who made a 'copy paste' Macro, and are now having problems modifying that macro (VBA code) to do other things.

Explicitly using `Copy, Paste, PasteSpecial` is extremely slow, and likely to introduce various unintended consequences when used on the `Range` object.

The questions keep on coming, the answers -- some good, some not so good -- keep coming, and I feel like that particular type of question has a solution. Bits and pieces of that solution have been posted again and again and yet the questions keep on coming. I hope that what i'm building here, the 'VBA - CopyRight' can be a source of knowledge and best practices for any VBA-related 'copy paste' questions, as well as provide some utilities that can simplify solving some complex issues that can be experiences when try to move Excel Range Data from one place to another.


