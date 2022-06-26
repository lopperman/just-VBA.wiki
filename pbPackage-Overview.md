``![](https://github.com/lopperman/VBA-pbUtil/blob/main/pbPackage/wikiBanner.png)
# pbPackage Help
***

ABOUT pbPackage

***
## Object Model **Properties**
***
### Property ButtonName
        Get ButtonName() As String

***
### Property ErrorSheet
        Get ErrorSheet() As Worksheet
***

### Function SetSourceSheet(srcSheet As Worksheet)

### Property PackageCreated
        Get PackageCreated() As Date

***
### Property RestoreDefaultState
        Get RestoreDefaultState() As Boolean
        Let RestoreDefaultState(restDefault As Boolean)
***
### Property RunTimeSeconds
        Get RunTimeSeconds() as Double

***
### Property IsManaged
        Get IsManaged() As Boolean

***
### Property ActionType

        Let ActionType(InitAction As InitActionEnum)
        Get ActionType() As InitActionEnum

Set Or Get the type of action that originated the package (iaAutoCode, iaEventResponse, iaButtonClick, iaManual)
***
### Property BypassRequiredAction

        Get BypassRequiredAction() As Boolean
        Let BypassRequiredAction(byPassReqActn As Boolean)

**NOTE: **_Using the 'BypassRequireidAction' is ignored unless both the following are true:_
1. You have set the value of this Private Const in the pbPackage class equal to True:

    Private Const CanRunReqAction As Boolean = True

2. You code written that returns a boolean (TRUE) if successful that can be called from within the `[RunRequiredAction](#RunRequiredAction)` Function.
***
### Property CanHideSource

        Get CanHideSource() As Boolean
        Let CanHideSource(vl As Boolean)

By default, this property is set to True. If True, and part of the pack includes navigating to a different worksheet, the `SourceSheet` will be hidden after the `Target` worksheet is activated.
***
### Property ReturnResult
_See Also [ExecuteCallByName](#ExecuteCallByName)_

        Get ReturnResult() As Boolean
        Let ReturnResult(rtRslt As Boolean)

Code can be executed as part of a package. There are 2 'types' of code a package can execute:  
1. A Public Sub/Function that is defined in a public module.  

    1.1 **A Return Value is NOT availabe on this type of call**

2. A Public Sub/Function that is defined in an private class and that object is available at the time the package is configured.

    2.1 For example if you have a private class called `Invoicer` and that is avaialable through a Public Property in a public module called `myInvoicer` then `myInvoicer` can be used as the 'call' object, and a Function/Sub in the `Invoicer` class can bee the call 'method name'
    2.2 If the Method being called is a Function, then the result of the call _can be_ stored in this `PackageResult` property if this (`ReturnResult`) property is set to True. 
***
### Property PackageResult

        Get PackageResult() As Variant
***
### Property Target 
        Get Target() As Worksheet 

***
### Property FailedPackage
        Get FailedPackage() As Boolean
***
### Property TargetSheet
        Get TargetSheet() As Worksheet

***
### Property IgnoreCleanup
        Get IgnoreCleanup() As Boolean
        Let IgnoreCleanup(ignore As Boolean)
***
### Property ProtectTargetSheet
        Get ProtectTargetSheet() As Boolean
        Let ProtectTargetSheet(protTarget As Boolean)
***
## Object Model **Functions**
***
### Function ExecuteCallByName
        Function ExecuteCallByName() As Boolean

***
### Function RunRequiredAction
        Function RunRequiredAction

***
### Function ModifyExecutionState(adjust
        Function ModifyExecutionState(adjust As ModifySuspendState)
***
### Function UnprotectSheets
        Function UnprotectSheets(ParamArray unprotSheets() As Variant)
***
### Function OnErrorRedirect

        Function OnErrorRedirect(ErrorSheet As Worksheet)

***
### Function SetTargetSheet
        Function SetTargetSheet(tarSheet As Worksheet)
***
### Function SetManager
**For my Reddit Friends, You'll have to wait a bit before I provide my Package Manager :-)**

        Function SetManager(pkgMgr As Object)
***







