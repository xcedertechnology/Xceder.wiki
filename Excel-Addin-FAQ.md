## How to call Xceder functions in VBA?

* Application.ExecuteExcel4Macro(...)
* Application.Run(...)

check here http://www.planatechsolutions.com/xllplus-online/start_mt_demo_background_xla.htm for detail

check here https://fastexcel.wordpress.com/2014/12/13/calling-xlamxllautomation-udfs-from-vba-evaluate-run-or-reference/ for the performance comparision

## _trade() need parameter array, how to call it in VBA?
The following is how to call _trade() in VBA. But in the current version, it will return the error, because _trade() function need be invoked from the Excel cell in order to store the submitted order No. Then, it can monitor the order status change and submit the replace/cancel requests accordingly

```vba
    Sub testArray()
        Dim arrayParam As Variant
        Dim result As Variant
        arrayParam = Array("CQG", "limit", "C.US.JNKK1617000", 7, -3, Missing, Missing, Missing, "test tag", "sell")
        result = Application.Run("_trade", arrayParam)
    End Sub
```

```vba
    Sub testRangeParam()
        Dim result As Variant
        Dim rangeParam As Range

        'assume the range C18:M18 is the cells for
        'provider,orderType,symbol,limit price,qty,currency,stopPrice,tradeAccount,tag(optional),closePosition(optional)
        Set rangeParam = ActiveSheet.Range("C18:M18")

        result = Application.Run("_trade", rangeParam)
    End Sub
```


