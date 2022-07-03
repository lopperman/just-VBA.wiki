![](https://github.com/lopperman/VBA-pbUtil/blob/main/pbPicklist/Media/wikiBanner.png)

* [pbPicklist.xlsm](https://github.com/lopperman/VBA-pbUtil/blob/main/pbPicklist/pbPicklist2.xlsm) 
* [Picklist in Action](https://github.com/lopperman/VBA-pbUtil/blob/main/pbPicklist/Media/pbPicklist.mov) 
* [Overview](https://github.com/lopperman/VBA-pbUtil/blob/main/pbPicklist/Media/pbPicklist-Overview.png)
* [General Info](https://github.com/lopperman/VBA-pbUtil/blob/main/pbPicklist/Media/pbPicklist-Info.png)
* [Code Example](https://github.com/lopperman/VBA-pbUtil/blob/main/pbPicklist/Media/pbPicklist-CodeExample.png)
* [Advanced Usage Options](https://github.com/lopperman/VBA-pbUtil/blob/main/pbPicklist/Media/pbPicklist-Advanced.png)
* [Demo Information](https://github.com/lopperman/VBA-pbUtil/blob/main/pbPicklist/Media/pbPIcklist-Demos.png)

WHAT IS THIS THING?


The pbPicklist is a customized Excel Worksheet that enables users to:

* Choose a single value from a list

* Choose 1 or More Values from a List

* Choose 0 Or More Values from a list -- if '0' is valid or a workflow.

The design and formatting automatically adjust as the pbPIcklist is used.

![](https://github.com/lopperman/VBA-pbUtil/blob/main/pbPicklist/Media/pbPicklist-Overview.png?raw=true)

For 'Single' Item Mode, a choice can be selected by Double-Clicking the Item, or by Selecting the Item and then Pressing the OK Button.

When 'Allow Multiple' is enabled, users select or deselect an item by double-clicking. An indicator show if an item is selected, and the current selection order. Order can be changed by deselecting and reselecting as needed.

KEYS AND VALUES

The pbPicklist can work with Keys and Values, or just Keys or just Values. Currently the following are supported as List Item sources (I plan to add collection soon as an optional source)

NOTE: All Keys and Values must be 'Simple' Types: Text, Dates, Boolan, or Numeric. Objects, including arrays, are not currently supported for Keys or Values.
***
* DICTIONARY - If A Dictionary is used as the input source, then KEYS and VALUES will be taken from the Dictionary keys and values.


* ARRAY - A 1 or 2 dimensional array can be used as the Keys and/or Values source. If the Array only has 1 dimension, or the array has 2 dimension but the 2nd dimension has matching Lbound/Ubound (Common for arrays dimensioned as (1 to N, 1 to 1), then the Keys and Values will be created from 'Dimension 1' and will match. Arrays with more 'columns' in the 2nd dimension acn be used as the input source for picklists, but only the first 2 'columns' in the array will be used.


* RANGE - A range can be used as the source for Keys and/or Picklist Values. Ranges with multiple areas are supported, however all range areas much have identical First and Last Column or an error will be raised. If the Range only has data for 1 column, the the picklist keys and values wiill be the same. The first column in the provided ranges is used for define KEYS. If you are unable to achieve the desired order of Range columns (For example trying to union 2 contiguous columns in an attempt to change the order), then try using a dictionary or Array instead.

KEYS are always hidden on the Picklist. KEYS are managed so that you can work with data types as needed, and be able to provide friendly selection options for users to choose data.

NOTE - Currently the developer is responsible for ensuring the order/sorting on the data before it's loaded as a list item, There are a variety of common tools in my VBA-pbUtil library which can be used to supllement and speed up any sorting or filtering you might want applied to the data before it hits the picklist.


RESPONSE TYPES

There are 7 formats that can used to enable your program/worksheet to most optimally be able to consume the choices selected by a user. Response types is set when Initializing the pbPicklist. (Initialization occurs for each use of the picklist)

    'PIcklist Response Types
    Public Enum PickResultAsParameter
        [_Error] = 0
        prSingleKey = 1
        prSingleValue = 2
        prSingleKeyValueAsArray = 3
        prKeysArray = 4
        prValuesArray = 5
        prKeysValuesArray = 6
        pr_fullpbPickResult = 7
    End Enum

* prSingleKey - Provide the Key (hidden) as a Variant to the Function or Sub arguement (for 'plSingle' Mode)

* prSingleValue - Provides the Value (Visible) selected from the picklist (for 'plSingle' Mode)

* prSingleKeyAndValueAsArray - Provides the Key and Value an array(1, 2), KEY=1, VALUE=2.

* prKeysArray - Provides 1 or More Selected keys, in the form of an Array. (Only valid if the picklist is configured for multiple selections)

* prValuesArray - Provides 1 or More Selected values, in the form of an array. (Only valid if the picklist is configured for multiple selections)

* prKeysValuesArray - Includes all Keys and Values. -- Helpful if you reequire both for any particular workflow.

* pr_fullpbPickResult - When this option is used, it will pass reference of itself which includes all the values above (plSingleKey to prKeysValuesArray) . Although this can be helpful for certain situation, pbPickResult is an object - as such it cann be passed to a Method in a Public Module. See download file for more specifics about this Response Options

More detail is available on the Demo file, and there are a number of demos you can run and then review the code as well.

There is a button on the 'Info' sheet in the download file, that will enable you to copy this pbPicklist to other workbooks. (By t he way, I fixed a bug in my 'demo sheets' template so that the Command Buttons wil be updated correctly when copying sheets. Please keep in mind there are a couple of other modules that you'll need to copy or export/import before using the pbPicklist.