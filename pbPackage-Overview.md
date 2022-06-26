![](https://github.com/lopperman/VBA-pbUtil/blob/main/pbPackage/wikiBanner.png)
## pbPackage Help
***

ABOUT pbPackage

***
### Object Model **Properties**
***
#### ActionType
`Public Property Let ActionType(InitAction As InitActionEnum)`

`Public Property Get ActionType() As InitActionEnum`

Set Or Get the type of action that originated the package (iaAutoCode, iaEventResponse, iaButtonClick, iaManual)

#### BypassRequiredAction

`Public Property Get BypassRequiredAction() As Boolean`

`Public Property Let BypassRequiredAction(byPassReqActn As Boolean)`

**NOTE: **_Using the 'BypassRequireidAction' is ignored unless both the following are true:_
1. You have set the value of this Private Const in the pbPackage class equal to True:

    `Private Const CanRunReqAction As Boolean = True`
2. You code written that returns a boolean (TRUE) if successful that can be called from within the `RunRequiredAction` Function.  _(See ObjectModel **Functions** for more details)_.




