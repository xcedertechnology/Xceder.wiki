Xceder Excel Addin will provide a set of functions to Excel. So you can use them in the worksheet cell formula. They are 4 groups

1. [Price](#price)  
2. [Order Action](#order-action)  
3. [Order Information](#order-information)  
4. [Utilities](#utilities) 


![](https://raw.githubusercontent.com/DT-Workshop/Xceder/master/images/function%20demo.png)

Xceder's functions all start with '\_'. In Excel function input bar, after type '\_' , you can get Xceder's function list.

![](https://raw.githubusercontent.com/DT-Workshop/Xceder/master/images/function%20list.png)

There are 4 types functions, order action, order information, price & utilities.

### Price

`_price(field, ordinal, provider, symbol, side)`
* **field**: specify the price field to be returned. blank, means to return all fields as array
* **ordinal**: start from 1st (best) price. For BID, best means the highest price, For ASK, best means the lowest price. When it is 0, means subscribe all the position price updates
* **provider**: specify  which provider the price is from
* **symbol**: counter's symbol string, the counter's tenor will be like USD/INR.1M or USD/INR.20160101
* **side**: side name, BID or ASK

subscribe the specified counter price with the specified side and field, such as BID/ASK. The field should be the one in the return of _priceFields(). When it is used in the Excel cell, it will notify the Excel to update the cell with the latest update through RTD 

### Order Action

`_submitOrder(provider, orderType, side, symbol, price, qty, currency, stopPrice, tradeAccount, tag, closePosition)`
* **provider**: specify the target provider for this order
* **orderType**: order's type, LIMIT/STOP
* **side**: side name, BUY/SELL
* **symbol**: counter's symbol string, the counter's tenor will be like USD/INR.1M or USD/INR.20160101            
* **price**: order's limit price, it is only for limit order
* **qty**: order's quantity, it must be positive (>0)
* **currency**: order's currency
* **stopPrice**: order's stop price, it is only for the stop order
* **tradeAccount**: order trading account from the provider, blank means to use the default account
* **tag**: tag the order, so can group them for statistic
* **closePosition**: (optional) close position flag, needed for options, default is false

submit the order to the specified provider. Return the submitted orderNo or error message

`_replaceOrder(orderID,qty,price,stopPrice)`
* **orderID**: target order's ID to be replaced
* **qty**: order's new quantity, it must be >= 0. 
* **price**: order's new price
* **stopPrice**: order's new stop price

replace the submitted order with the new qty and price to the specified provider, if the qty is 0, means to withdraw the order. Return the submitted replacement orderNo or error message
           
`_withdraw(orderNoOrGroupTag)`
* **orderNoOrGroupTag**: order's ID or group tag. if it is blank, withdraw all queueing orders
 
withdraw the specified one or group of orders

`_trade(object[] orderInfo)`
* **orderInfo**: specify the order's information as array of [provider,orderType,symbol,limit price,qty,currency,stopPrice,tradeAccount,tag(optional),closePosition(optional)]

auto monitor the submitted order. If the submitted order is different from the parameters provided, replace/withdraw the previous submitted order with the new parameters.It uses the sign of qty to decide the order side (BUY/SELL). 

   _When the qty is positive (>0), the side is BUY_

   _When the qty is negative (<0), the side is SELL_

   _When the qty is 0, it will try to withdraw the submitted order._ 

### Order Information

`_order(field,ordinal,fieldFilters,fieldValues)`
* **field**: order field to be returned. blank, means to return all fields as array
* **ordinal**: ordinal for the order within the specified conditions, such as provider,symbol... 1 means the first order in the list. negative number will count the order from the end, -1 means the last order
* **fieldFilters**: specify order fields name to filter the orders. If it is empty, means return all the submitted orders            
* **fieldValues**: specify order fields value to filter the orders. The sequence must be same as the fieldFilters parameter

subscribe the specified order updates. When it is used in the Excel cell, it will notify the Excel to update the cell with the latest update through RTD 
            
`_orderStatistic(attribute,fieldFilters,fieldValues)`
* **attribute**: statistic attribute to be returned. blank, means to return all attributes as array
* **fieldFilters**: specify order fields name to filter the orders. If it is empty, means return all the submitted orders
* **fieldValues**: specify order fields value to filter the orders. The sequence must be same as the fieldFilters parameter

subscribe the order group statistic for those orders match all the specified criteria. When it used in the Excel cell, it will notify the Excel to update the cell with the latest update through RTD 

### Utilities
`_priceFields()`

list price fields

`_orderFields()`

list order fields

`_orderStatisticAttributes()`

list order statistic attributes

`_orderTypes()`

list order types

`_sides()`

list the side names

`_toArray(object[] param1,object[] param2,object[] param3,object[] param4,object[] param5,object[] param6,object[] param7,object[] param8,object[] param9,object[] param10)`

join the parameters into one array

