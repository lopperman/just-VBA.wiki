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

#### BypassRequiredActions

`Public Property Get BypassRequiredAction() As Boolean`

`Public Property Let BypassRequiredAction(byPassReqActn As Boolean)`

