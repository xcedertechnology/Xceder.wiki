### How to call Xceder functions in VBA?

* Application.ExecuteExcel4Macro(...)
* Application.Run(...)

check here http://www.planatechsolutions.com/xllplus-online/start_mt_demo_background_xla.htm for detail

check here https://fastexcel.wordpress.com/2014/12/13/calling-xlamxllautomation-udfs-from-vba-evaluate-run-or-reference/ for the performance comparision

### What is the purpose of _trade()? What is the difference between _trade() and _submitOrder()?
_trade() is to combine the _submitOrder(), _replaceOrder(). It will monitor the submitted order status before applying the new parameter (replacement). It uses the _submitOrder() to submit the new order and _replaceOrder() to replace the underlying order.

Its working flow is
 
1. submit 1 order (_submitOrder()) and store the submitted orderNo in the cell
2. replace/cancel (_replaceOrder()) the submitted order and store the new orderNo in the cell
3. if the underlying order is in the final stage (REJECTED, FILL, CANCELLED), stop

the step 2 is triggered when the _trade() invoked with the different parameters
in another words, _trade() will only submit 1 order and keep monitoring its status and apply the new parameter when it is still working order

### _trade() cell shows the message, "9478:order is not replaceable because it is FILL", what does it mean?
This is because the underlying order is in the final stage. So _trade() can't replace it anymore. The message has 2 parts, 

* orderNo

  orderNo is the target order to be replaced

* detail

  The detail reason 

### _trade() need parameter array, how to call it in VBA?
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


