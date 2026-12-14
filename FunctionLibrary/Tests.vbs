'==============================================================================
' Tests.vbs
'   One Sub per test case. The Sub name goes in the Function_Name column of
'   TestData\Execution.csv; the TestData column arrives as dictData.
'
'   The browser is already open on BASE_URL (or dictData("url")) when the Sub
'   starts and is closed after it ends (OPEN_BROWSER_PER_TEST=true).
'==============================================================================

'------------------------------------------------------------------------------
' TC_Sample_OpenApplication
'   Smoke test that works against any site: checks the app opened from .env.
'   TestData (optional):  title:<text expected in the page title>
'------------------------------------------------------------------------------
Sub TC_Sample_OpenApplication(dictData)
    Dim expectedTitle

    VerifyObjectExist GetBrowser(), 10, "Browser is open"
    VerifyUrlContains HostOf(GetConfig("BASE_URL")), "Application URL loaded"

    expectedTitle = GetData(dictData, "title", "")
    If expectedTitle <> "" Then
        VerifyPageTitleContains expectedTitle, "Page title contains '" & expectedTitle & "'"
    End If
End Sub


'------------------------------------------------------------------------------
' TC_Sample_Login  (template - update AppFunctions.Login objects first)
'   TestData (optional):  user:${APP_USERNAME};pass:${APP_PASSWORD}
'------------------------------------------------------------------------------
Sub TC_Sample_Login(dictData)
    Dim status

    status = Login(GetData(dictData, "user", ""), GetData(dictData, "pass", ""))
    RunStep "Login to application", status
    If Not status Then Exit Sub

    ' ... your scenario steps here ...

    RunStep "Logout from application", Logout()
End Sub


'------------------------------------------------------------------------------
' Helpers used by the samples
'------------------------------------------------------------------------------
Function HostOf(url)
    Dim s, p
    s = url
    p = InStr(s, "://")
    If p > 0 Then s = Mid(s, p + 3)
    p = InStr(s, "/")
    If p > 0 Then s = Left(s, p - 1)
    HostOf = s
End Function


'------------------------------------------------------------------------------
' TC_C9652593_CancelSalesOrder   (TestRail C9652593 - Cancel a Sales Order)
'   TestData:  salesId:<optional fixed order number>
'   Without salesId the script picks, at run time, the LAST order with status "Open order" in All sales orders
'   (the cancel is irreversible, so a fresh order is taken every run). Needs an Open order with no lines
'   processed for delivery, the legal entity (D365_COMPANY in .env) and a user allowed to cancel.
'------------------------------------------------------------------------------
Sub TC_C9652593_CancelSalesOrder(dictData)
    Dim salesId, status, msg, expectedMsg
    salesId = GetData(dictData, "salesId", "")
    expectedMsg = "Do you want to cancel all line quantities that are not processed for delivery in the selected sales orders?"

    status = D365_EnsureLoggedIn()
    RunStep "Login to Dynamics 365", status
    If Not status Then Exit Sub

    ' Step 1: Sales and marketing > All sales orders
    status = D365_OpenMenuItem("SalesTableListPage", "Step 1 - Navigate to Sales and marketing > All sales orders")
    If Not status Then Exit Sub

    ' Step 2: select the last sales order with status Open order (found at run time)
    If salesId = "" Or Left(salesId, 1) = "<" Then
        salesId = D365_FindLastOpenSalesOrder("Step 2 - Find last Open order")
        If salesId = "" Then Exit Sub
    End If
    status = D365_SelectSalesOrder(salesId, "Step 2 - Select sales order " & salesId)
    If Not status Then Exit Sub

    ' Step 3: Sales order > Maintain > Cancel, expect the Yes/No message
    status = D365_ClickMaintainCancel("Step 3 - Maintain > Cancel")
    If Not status Then Exit Sub
    msg = D365_GetDialogText()
    VerifyContains msg, expectedMsg, "Step 3 - Cancel confirmation message is displayed"

    ' Step 4: Yes, order is cancelled
    status = D365_ClickDialogButton("Yes", "Step 4 - Click Yes")
    If Not status Then Exit Sub
    VerifyContains D365_GetSalesStatus(), "Cancel", "Step 4 - Sales order status is Cancelled"
End Sub


'------------------------------------------------------------------------------
' TC_C9652592_CreateSalesOrder   (TestRail C9652592 - Creation of Sales Order, order to delivery)
'   TestData (all optional, defaults = the values of the case):
'     customer:S005471;item:RD-RS-LA;qty:2;payMethod:cash;workUser:rohita
'   Found at run time: sales order number (order header), payment amount (balance on the payment screen),
'   wave / work / shipment (through the new order). Needs stock for the item, the MAO allocation,
'   the legal entity (D365_COMPANY in .env) and a user allowed to sell, take payment, release and post.
'   TODO(C9652592): every control name / label is unconfirmed - verify with Object Spy.
'------------------------------------------------------------------------------
Sub TC_C9652592_CreateSalesOrder(dictData)
    Dim customer, item, qty, payMethod, workUser, status, salesId, alloc

    customer = GetData(dictData, "customer", "S005471")
    item = GetData(dictData, "item", "RD-RS-LA")
    qty = GetData(dictData, "qty", "2")
    payMethod = GetData(dictData, "payMethod", "cash")
    workUser = GetData(dictData, "workUser", "rohita")

    status = D365_EnsureLoggedIn()
    RunStep "Login to Dynamics 365", status
    If Not status Then Exit Sub

    ' Step 1: Sales and marketing > All sales orders
    status = D365_OpenMenuItem("SalesTableListPage", "Step 1 - Navigate to Sales and marketing > All sales orders")
    If Not status Then Exit Sub

    ' Step 2: New -> Create sales order dialog (the Sales order summary panel is cancelled when shown)
    status = D365FO_ClickCtl("SystemDefinedNewButton", "New", "Step 2 - Click New")
    If Not status Then Exit Sub

    ' Steps 3-4: customer account, OK -> New sales order page
    status = D365_CreateSalesOrder(customer, "Steps 3-4 - Create order for " & customer)
    If Not status Then Exit Sub
    salesId = D365FO_GetSalesIdFromHeader()
    VerifyTrue (salesId <> ""), "Step 4 - New sales order page opened (order '" & salesId & "')"
    If salesId = "" Then Exit Sub

    ' Steps 5-6: Sales order lines > Add line, item + quantity
    status = D365_AddSalesLine(item, qty, "Steps 5-6 - Add sales line")
    If Not status Then Exit Sub
    ' TODO(C9652592): verify the populated item field (site)
    VerifyTrue (D365FO_GetInput("InventSiteId") <> ""), "Step 6 - Item related fields (site) are populated"

    ' Step 7: the SNPOUniteMAOAllocationId column is in the grid below the Sales order lines section (quick check, no tab search)
    VerifyTrue D365_AllocationColumnVisible(15), "Step 7 - Column SNPOUniteMAOAllocationId is visible in the sales order lines grid"

    ' Steps 8-9: Sell > Confirm now
    status = D365FO_ClickLabel("Sell", "Step 8 - Click Sell")
    If Not status Then Exit Sub
    ' Step 9: the case says "Confirm now (if not enabled click refresh until it gets enabled)". The enabled state is not readable from the DOM
    ' (the aria-disabled check passed while the button was still greyed out, the click was a no-op and Complete never came), so use the
    ' visible effect: click, wait for Complete (only shown once the order is confirmed), else refresh and click again.
    status = D365_ConfirmNowUntilDone(150, "Step 9 - Click Confirm now")
    VerifyTrue status, "Step 9 - Confirm now clicked once enabled and the order is confirmed (Complete is available)"
    If Not status Then Exit Sub

    ' Step 10: Complete -> payment screen
    ' TODO(C9652592): the tab holding Complete is not named in the case; the likely tabs are tried
    ' Root cause of the failure: Complete only shows on the Sell tab after the confirmation has finished (it was found there in the earlier
    ' runs after a long wait + refresh). Poll: refresh the order, go back to Sell, look for Complete; other tabs only as last resort.
    D365_WaitCompleteButton 90
    If Not D365FO_LabelExists("Complete", 2) Then D365FO_OpenTabWith "Complete", Array("Commerce", "Sales order", "General", "Manage")
    status = D365FO_ClickLabel("Complete", "Step 10 - Click Complete")
    If Not status Then Exit Sub
    VerifyObjectExist GetPage().WebElement("xpath:=(//*[normalize-space(text())='Payments'])[1]"), 20, "Step 10 - Payment screen is displayed"

    ' Steps 11-13: Payments > Add, cash, balance, OK, Submit
    status = D365_PayCash(payMethod, "Steps 11-13 - Cash payment")
    If Not status Then Exit Sub

    ' Step 14: Warehouse > Release to warehouse -> wave
    status = D365FO_ClickRibbonTab("Warehouse", "Step 14 - Warehouse tab")
    If Not status Then Exit Sub
    status = D365FO_ClickLabel("Release to warehouse", "Step 14 - Release to warehouse")
    If Not status Then Exit Sub
    ' TODO(C9652592): verify the wave confirmation text
    VerifyTrue D365FO_WaitTextContains("has been submitted to run in a batch", 60), "Step 14 - Wave generated (message: Wave ... has been submitted to run in a batch)"

    ' Step 15: Warehouse > Work details -> Work page
    ' Root cause of the failure: the ribbon Warehouse tab only holds Loads + Release to warehouse. Work details is in the Warehouse dropdown
    ' of the Sales order lines grid (Shipment details / Load details / Work details), so use that button here (last match = grid button).
    status = D365FO_ClickLabel("Warehouse", "Step 15 - Warehouse dropdown of the Sales order lines")
    If Not status Then Exit Sub
    status = D365FO_ClickLabel("Work details", "Step 15 - Work details")
    If Not status Then Exit Sub
    VerifyObjectExist GetPage().WebElement("xpath:=(//*[@data-dyn-controlname='WHSWorkTable' or normalize-space(text())='Work'])[1]"), 20, "Step 15 - Work page is open"

    ' Root cause of the failure: the wave runs in a batch, the Work page was opened before the work existed (empty grid, Complete work disabled).
    VerifyTrue D365_WaitWorkRows(180, "Step 15"), "Step 15 - Work of the order is listed"
    Wait 20
    ' Steps 16-19: complete the work as the work user
    status = D365_CompleteWork(workUser, "Steps 16-19 - Complete work")
    If Not status Then Exit Sub

    ' Step 20: Back
    VerifyTrue D365FO_BackToWorkPage("Step 20 - Back"), "Step 20 - Back to the Work page"

    ' Steps 21-22: Shipment > Complete shipment, then select the sales order again
    status = D365FO_ClickLabel("Shipment", "Step 21 - Shipment")
    If Not status Then Exit Sub
    ' Root cause of the failure: on this environment the Shipment tab of the Work page only holds "Confirm shipment" (no "Complete shipment"),
    ' so use the button the tab offers: "Complete shipment" when present, else "Confirm shipment".
    If D365FO_LabelExists("Complete shipment", 3) Then
        status = D365FO_ClickLabel("Complete shipment", "Step 21 - Complete shipment")
    Else
        status = D365FO_ClickLabel("Confirm shipment", "Step 21 - Complete shipment (button is named Confirm shipment)")
    End If
    If Not status Then Exit Sub
    ' TODO(C9652592): verify the shipment completed message
    VerifyTrue (D365FO_WaitTextContains("ompleted", 30) Or D365FO_WaitTextContains("onfirmed", 5)), "Step 21 - Shipment completed / confirmed"
    status = D365_OpenMenuItem("SalesTableListPage", "Step 22 - All sales orders")
    If Not status Then Exit Sub
    status = D365_SelectSalesOrder(salesId, "Step 22 - Select sales order " & salesId)
    If Not status Then Exit Sub

    ' Steps 23-25: Pick and pack > Post packing slip, OK, OK -> Delivered
    status = D365FO_ClickTab("Pick and pack", "Step 23 - Pick and pack")
    If Not status Then Exit Sub
    status = D365FO_ClickLabel("Post packing slip", "Step 23 - Post packing slip")
    If Not status Then Exit Sub
    VerifyObjectExist GetPage().WebElement("xpath:=(//*[contains(normalize-space(text()),'acking slip')])[1]"), 15, "Step 23 - Packing slip posting dialog is open"
    status = D365FO_ClickLabel("OK", "Step 24 - Click OK")
    If Not status Then Exit Sub
    D365FO_ClickLabel "OK", "Step 25 - Click OK"
    ' Root cause of the failure: the order did become Delivered (screenshot) but the status cell is not matched by text() alone.
    VerifyTrue D365_WaitStatusText("Delivered", 90), "Step 25 - Sales order " & salesId & " status is Delivered (was Open order)"
End Sub


'------------------------------------------------------------------------------
' TC_C9652910_SalesOrderMultiSkuAllocated   (TestRail C9652910 - Sales order with multiple SKU / quantities, MAO allocation, order to delivered)
'   TestData (all optional, defaults = the values of the case):
'     customer:S005471;item1:RD-RS-LA;item2:SM-T-M;qty:2;requisition:abcd;delivery:Fedex-2d;origin:Email/Phone;payMethod:cash;workUser:rohita
'   Found at run time: sales order number, MAO allocation id (polled), payment amount (balance), shipment id, wave, work.
'   TODO(C9652910): DATA VALIDATION REQUIRED - the case says "quantity more than 1" without a value (2 is used, override with qty:).
'   TODO(C9652910): the case title says "validate in MAO" but no step opens MAO; the allocation is checked in D365 only.
'   TODO(C9652910): unconfirmed control names / labels (Object Spy): Customer requisition, Mode of delivery, Sales origin, wave id link,
'                   Pack search + page, container dialogs, Length / Width / Height.
'------------------------------------------------------------------------------
Sub TC_C9652910_SalesOrderMultiSkuAllocated(dictData)
    Dim customer, item1, item2, qty, requisition, delivery, origin, payMethod, workUser
    Dim status, salesId, alloc, shipmentId, site, wh

    customer = GetData(dictData, "customer", "S005471")
    item1 = GetData(dictData, "item1", "RD-RS-LA")
    item2 = GetData(dictData, "item2", "SM-T-M")
    qty = GetData(dictData, "qty", "2")
    requisition = GetData(dictData, "requisition", "abcd")
    delivery = GetData(dictData, "delivery", "Fedex-2d")
    origin = GetData(dictData, "origin", "Email/Phone")
    payMethod = GetData(dictData, "payMethod", "cash")
    workUser = GetData(dictData, "workUser", "rohita")

    status = D365_EnsureLoggedIn()
    RunStep "Login to Dynamics 365", status
    If Not status Then Exit Sub

    ' Step 1: All sales orders
    status = D365_OpenMenuItem("SalesTableListPage", "Step 1 - Navigate to Accounts receivable > Orders > All sales orders")
    If Not status Then Exit Sub
    VerifyObjectExist D365FO_Ctl("SystemDefinedNewButton"), 15, "Step 1 - All sales orders list is displayed"

    ' Step 2: New, header fields, OK
    status = D365FO_ClickCtl("SystemDefinedNewButton", "New", "Step 2 - Click New")
    If Not status Then Exit Sub
    status = D365_CreateSalesOrderFull(customer, requisition, delivery, origin, "Step 2 - Create order for " & customer)
    If Not status Then Exit Sub
    salesId = D365FO_GetSalesIdFromHeader()
    VerifyTrue (salesId <> ""), "Step 2 - New sales order created for " & customer & " (order '" & salesId & "')"
    If salesId = "" Then Exit Sub

    ' Step 3: two lines, quantity > 1 each, saved
    VerifyTrue (CDbl(qty) > 1), "Step 3 - Quantity of each line is more than 1 (" & qty & ")"
    status = D365_AddSalesLine(item1, qty, "Step 3 - Add line " & item1)
    If Not status Then Exit Sub
    status = D365_AddSalesLine(item2, qty, "Step 3 - Add line " & item2)
    If Not status Then Exit Sub

    ' Step 4: column SNPOUniteMAOAllocationId visible and the allocation id populated (MAO answers asynchronously: refresh until it is there)
    VerifyTrue D365_AllocationColumnVisible(15), "Step 4 - Column SNPOUniteMAOAllocationId is visible in the sales order lines grid"
    alloc = D365_WaitAllocationIds(2, 240)
    VerifyTrue (alloc <> ""), "Step 4 - MAO allocation id is populated on both lines ('" & alloc & "')"

    ' Step 5: expedite order, allocated to a store. Site / warehouse of the line are logged and reused for the Pack check (step 24).
    site = D365FO_GetInputAny("InventSiteId")
    wh = D365FO_GetInputAny("InventLocationId")
    LogInfo "Step 5 - Allocation", "Line site='" & site & "' warehouse='" & wh & "' (expedite: store warehouse expected)"
    ' TODO(C9652910): no way is given to tell a store from a DC warehouse - needs a person to name the check

    ' Steps 6-7: Sell > Confirm now (until confirmed), Complete shows
    status = D365FO_ClickLabel("Sell", "Step 6 - Click Sell")
    If Not status Then Exit Sub
    status = D365_ConfirmNowUntilDone(150, "Step 7 - Click Confirm now")
    VerifyTrue status, "Step 7 - Order confirmed without errors, Complete is available"
    If Not status Then Exit Sub

    ' Steps 8-11: Complete -> payment screen, Add, cash, balance, OK, Submit
    D365_WaitCompleteButton 90
    If Not D365FO_LabelExists("Complete", 2) Then D365FO_OpenTabWith "Complete", Array("Commerce", "Sales order", "General", "Manage")
    status = D365FO_ClickLabel("Complete", "Step 8 - Click Complete")
    If Not status Then Exit Sub
    VerifyObjectExist GetPage().WebElement("xpath:=(//*[normalize-space(text())='Payments'])[1]"), 20, "Step 8 - Payment screen is displayed"
    status = D365_PayCash(payMethod, "Steps 9-11 - Cash payment")
    If Not status Then Exit Sub

    ' Step 12: Warehouse > Release to warehouse
    status = D365FO_ClickRibbonTab("Warehouse", "Step 12 - Warehouse tab")
    If Not status Then Exit Sub
    status = D365FO_ClickLabel("Release to warehouse", "Step 12 - Release to warehouse")
    If Not status Then Exit Sub
    VerifyTrue D365_WaitWaveMessage(90), "Step 12 - Released to warehouse (wave created for the shipment)"

    ' Step 13: Shipment details
    status = D365_OpenShipmentDetails("Step 13 - Shipment details")
    VerifyTrue status, "Step 13 - Shipment details page is open"
    If Not status Then Exit Sub
    shipmentId = D365_ReadShipmentId()
    VerifyTrue (shipmentId <> ""), "Step 13 - Shipment id read at run time ('" & shipmentId & "')"
    If shipmentId = "" Then Exit Sub

    ' Steps 14-16: wave id link, select shipment, Process
    status = D365_ProcessWaveOfShipment(shipmentId, "Steps 14-16 - Process wave")
    If Not status Then Exit Sub
    VerifyTrue D365FO_WaitTextContains("rocessed", 60), "Step 16 - Wave is processed"

    ' Step 17: back to the order, Warehouse > Work details
    ' the order number in the All sales orders list does not open the details form here: go back through the history first
    status = D365_BackToOrder(salesId, "Step 17 - Back to the order")
    If Not status Then
        status = D365_OpenMenuItem("SalesTableListPage", "Step 17 - All sales orders")
        If Not status Then Exit Sub
        status = D365_SelectSalesOrder(salesId, "Step 17 - Select sales order " & salesId)
        If Not status Then Exit Sub
        status = D365_EnsureOrderDetailsOpen(salesId, "Step 17 - Order details")
        If Not status Then Exit Sub
    End If
    status = D365FO_ClickLabel("Warehouse", "Step 17 - Warehouse dropdown of the Sales order lines")
    If Not status Then Exit Sub
    status = D365FO_ClickLabel("Work details", "Step 17 - Work details")
    If Not status Then Exit Sub
    VerifyObjectExist GetPage().WebElement("xpath:=(//*[@data-dyn-controlname='WHSWorkTable' or normalize-space(text())='Work'])[1]"), 20, "Step 17 - Work page is open"
    VerifyTrue D365_WaitWorkRows(300, "Step 17"), "Step 17 - Work of the order is listed"
    Wait 20
    ' Steps 18-21: Work > Complete work, user, Validate, Complete work
    status = D365_CompleteWork(workUser, "Steps 18-21 - Complete work")
    If Not status Then Exit Sub
    VerifyTrue D365FO_BackToWorkPage("Step 21 - Back"), "Step 21 - Back to the Work page"
    ' The Work page after Back is a cached copy (it still showed Open after Complete work): refresh until the work header is Closed
    VerifyTrue D365_WaitStatusText("Closed", 90), "Step 21 - Work status is Closed after Complete work"

    ' Steps 22-35: Pack the shipment (id from step 13)
    status = D365_PackShipment(shipmentId, site, wh, "Steps 22-26 - Pack")
    If Not status Then Exit Sub
    status = D365_PackContainer("Steps 27-35 - Container")
    If Not status Then Exit Sub

    ' Steps 36-37: shipment details, Confirm shipment (Loaded -> Shipped)
    status = D365_OpenShipmentFromPack(shipmentId, "Step 36 - Click shipment id")
    If Not status Then Exit Sub
    status = D365FO_ClickLabel("Confirm shipment", "Step 37 - Confirm shipment")
    If Not status Then Exit Sub
    VerifyTrue D365FO_WaitText("Shipped", 60), "Step 37 - Shipment status is Shipped (was Loaded)"

    ' Steps 38-39: back to All sales orders, select the order of this run
    status = D365_OpenMenuItem("SalesTableListPage", "Step 38 - All sales orders")
    If Not status Then Exit Sub
    status = D365_SelectSalesOrder(salesId, "Step 39 - Select sales order " & salesId)
    If Not status Then Exit Sub
    ' The case only selects the order in the list; the list's action pane already has Pick and pack (the order number link does not open the
    ' details form here, screenshot: list with the order selected), so the order details page is not required.

    ' Steps 40-42: Pick and pack > Post packing slip, OK, OK -> Delivered
    status = D365FO_ClickTab("Pick and pack", "Step 40 - Pick and pack")
    If Not status Then Exit Sub
    status = D365FO_ClickLabel("Post packing slip", "Step 40 - Post packing slip")
    If Not status Then Exit Sub
    VerifyObjectExist GetPage().WebElement("xpath:=(//*[contains(normalize-space(text()),'acking slip')])[1]"), 15, "Step 40 - Packing slip posting dialog is open"
    status = D365FO_ClickLabel("OK", "Step 41 - Click OK")
    If Not status Then Exit Sub
    D365FO_ClickLabel "OK", "Step 42 - Click OK"
    VerifyTrue D365_WaitStatusText("Delivered", 90), "Step 42 - Sales order " & salesId & " status is Delivered (was Open order)"
End Sub


'------------------------------------------------------------------------------
' TC_C21456407_CreateSalesOrderFedexSO   (TestRail C21456407 - Creation of Sales Order (STA- Fedex-SO), order to delivered)
'   TestData (all optional, defaults = the values of the case):
'     customer:S005471;item:RD-RS-LA;qty:2;requisition:abcd;delivery:Fedex-SO;origin:Email/Phone;payMethod:cash;workUser:rohita
'   Found at run time: sales order number, MAO allocation id (polled), payment amount (balance), shipment id, wave, work.
'   Reuses the helpers of C9652592 / C9652910 (same flow, one item line, delivery mode Fedex-SO).
'   TODO(C21456407): DATA VALIDATION REQUIRED - step 3 of the case has an empty "Select" bullet; nothing is selected for it.
'   TODO(C21456407): verify with Object Spy: delivery mode "Fedex-SO", Pack page / container dialogs, Length / Width / Height.
'   TODO(C21456407): step 26 "site / warehouse match the allocated warehouse" is checked against the order line values (as in C9652910).
'------------------------------------------------------------------------------
Sub TC_C21456407_CreateSalesOrderFedexSO(dictData)
    Dim customer, item, qty, requisition, delivery, origin, payMethod, workUser
    Dim status, salesId, alloc, shipmentId, site, wh

    customer = GetData(dictData, "customer", "S005471")
    item = GetData(dictData, "item", "RD-RS-LA")
    qty = GetData(dictData, "qty", "2")
    requisition = GetData(dictData, "requisition", "abcd")
    delivery = GetData(dictData, "delivery", "Fedex-SO")
    origin = GetData(dictData, "origin", "Email/Phone")
    payMethod = GetData(dictData, "payMethod", "cash")
    workUser = GetData(dictData, "workUser", "rohita")

    status = D365_EnsureLoggedIn()
    RunStep "Login to Dynamics 365", status
    If Not status Then Exit Sub

    ' Step 1: Accounts receivable > Orders > All sales orders
    status = D365_OpenMenuItem("SalesTableListPage", "Step 1 - Navigate to Accounts receivable > Orders > All sales orders")
    If Not status Then Exit Sub
    VerifyObjectExist D365FO_Ctl("SystemDefinedNewButton"), 15, "Step 1 - All sales orders list is displayed"

    ' Steps 2-3: New, customer, requisition, mode of delivery, sales origin, OK
    status = D365FO_ClickCtl("SystemDefinedNewButton", "New", "Step 2 - Click New")
    If Not status Then Exit Sub
    status = D365_CreateSalesOrderFull(customer, requisition, delivery, origin, "Step 3 - Create order for " & customer)
    If Not status Then Exit Sub
    salesId = D365FO_GetSalesIdFromHeader()
    VerifyTrue (salesId <> ""), "Step 3 - New sales order created for " & customer & " (order '" & salesId & "')"
    If salesId = "" Then Exit Sub

    ' Steps 4-5: Sales order lines > Add line, item + quantity; item related fields populated
    status = D365_AddSalesLine(item, qty, "Steps 4-5 - Add sales line " & item)
    If Not status Then Exit Sub
    VerifyTrue (D365FO_GetInput("InventSiteId") <> ""), "Step 5 - Item related fields (site) are populated"

    ' Step 6: column SNPOUniteMAOAllocationId visible and the allocation id populated (asynchronous: refresh until it is there)
    VerifyTrue D365_AllocationColumnVisible(15), "Step 6 - Column SNPOUniteMAOAllocationId is visible in the sales order lines grid"
    alloc = D365_WaitAllocationIds(1, 240)
    VerifyTrue (alloc <> ""), "Step 6 - MAO allocation id is populated on the line ('" & alloc & "')"
    site = D365FO_GetInputAny("InventSiteId")
    wh = D365FO_GetInputAny("InventLocationId")

    ' Steps 7-8: Sell > Confirm now (until confirmed)
    status = D365FO_ClickLabel("Sell", "Step 7 - Click Sell")
    If Not status Then Exit Sub
    status = D365_ConfirmNowUntilDone(150, "Step 8 - Click Confirm now")
    VerifyTrue status, "Step 8 - Order confirmed, Complete is available"
    If Not status Then Exit Sub

    ' Steps 9-12: Complete -> payment screen, Add, cash, balance, OK, Submit
    D365_WaitCompleteButton 90
    If Not D365FO_LabelExists("Complete", 2) Then D365FO_OpenTabWith "Complete", Array("Commerce", "Sales order", "General", "Manage")
    status = D365FO_ClickLabel("Complete", "Step 9 - Click Complete")
    If Not status Then Exit Sub
    VerifyObjectExist GetPage().WebElement("xpath:=(//*[normalize-space(text())='Payments'])[1]"), 20, "Step 9 - Payment screen is displayed"
    status = D365_PayCash(payMethod, "Steps 10-12 - Cash payment")
    If Not status Then Exit Sub

    ' Step 13: Warehouse > Release to warehouse -> wave
    status = D365FO_ClickRibbonTab("Warehouse", "Step 13 - Warehouse tab")
    If Not status Then Exit Sub
    status = D365FO_ClickLabel("Release to warehouse", "Step 13 - Release to warehouse")
    If Not status Then Exit Sub
    VerifyTrue D365_WaitWaveMessage(90), "Step 13 - Wave generated"

    ' Step 14: Shipment details
    status = D365_OpenShipmentDetails("Step 14 - Shipment details")
    VerifyTrue status, "Step 14 - Shipment details page is open"
    If Not status Then Exit Sub
    shipmentId = D365_ReadShipmentId()
    VerifyTrue (shipmentId <> ""), "Step 14 - Shipment id read at run time ('" & shipmentId & "')"
    If shipmentId = "" Then Exit Sub

    ' Steps 15-17: wave id link, select shipment, Process
    status = D365_ProcessWaveOfShipment(shipmentId, "Steps 15-17 - Process wave")
    If Not status Then Exit Sub
    VerifyTrue D365FO_WaitTextContains("rocessed", 60), "Step 17 - Wave is processed"

    ' Step 18: back to the order, Warehouse > Work details
    status = D365_BackToOrder(salesId, "Step 18 - Back to the order")
    If Not status Then
        status = D365_OpenMenuItem("SalesTableListPage", "Step 18 - All sales orders")
        If Not status Then Exit Sub
        status = D365_SelectSalesOrder(salesId, "Step 18 - Select sales order " & salesId)
        If Not status Then Exit Sub
        status = D365_EnsureOrderDetailsOpen(salesId, "Step 18 - Order details")
        If Not status Then Exit Sub
    End If
    status = D365FO_ClickLabel("Warehouse", "Step 18 - Warehouse dropdown of the Sales order lines")
    If Not status Then Exit Sub
    status = D365FO_ClickLabel("Work details", "Step 18 - Work details")
    If Not status Then Exit Sub
    VerifyObjectExist GetPage().WebElement("xpath:=(//*[@data-dyn-controlname='WHSWorkTable' or normalize-space(text())='Work'])[1]"), 20, "Step 18 - Work page is open"
    VerifyTrue D365_WaitWorkRowsStrict(420, "Step 18"), "Step 18 - Work of the order is listed (Work ID shown in the grid)"

    ' Steps 19-22: Work > Complete work, user, Validate, Complete work
    status = D365_CompleteWork(workUser, "Steps 19-22 - Complete work")
    If Not status Then Exit Sub

    ' Steps 23-24: shipment id (kept from step 14), Back
    VerifyTrue D365FO_BackToWorkPage("Step 24 - Back"), "Step 24 - Back to the Work page"
    VerifyTrue D365_WaitStatusText("Closed", 90), "Step 22 - Work status is Closed after Complete work"

    ' Steps 25-28: Pack search, profile check (site / warehouse), OK, shipment id
    status = D365_PackShipment(shipmentId, site, wh, "Steps 25-28 - Pack")
    If Not status Then Exit Sub
    ' Steps 29-37: new container, select lines, Pack, close container, weight / dimensions, OK
    status = D365_PackContainer("Steps 29-37 - Container")
    If Not status Then Exit Sub

    ' Steps 38-39: shipment id link, complete shipment (this environment names the button "Confirm shipment")
    status = D365_OpenShipmentFromPack(shipmentId, "Step 38 - Click shipment id")
    If Not status Then Exit Sub
    If D365FO_LabelExists("Complete shipment", 3) Then
        status = D365FO_ClickLabel("Complete shipment", "Step 39 - Complete shipment")
    Else
        status = D365FO_ClickLabel("Confirm shipment", "Step 39 - Complete shipment (button is named Confirm shipment)")
    End If
    If Not status Then Exit Sub
    VerifyTrue D365FO_WaitText("Shipped", 60), "Step 39 - Shipment is completed (status Shipped)"

    ' Step 40: select the sales order of this run
    status = D365_OpenMenuItem("SalesTableListPage", "Step 40 - All sales orders")
    If Not status Then Exit Sub
    status = D365_SelectSalesOrder(salesId, "Step 40 - Select sales order " & salesId)
    If Not status Then Exit Sub

    ' Steps 41-43: Pick and pack > Post packing slip, OK, OK -> Delivered
    status = D365FO_ClickTab("Pick and pack", "Step 41 - Pick and pack")
    If Not status Then Exit Sub
    status = D365FO_ClickLabel("Post packing slip", "Step 41 - Post packing slip")
    If Not status Then Exit Sub
    VerifyObjectExist GetPage().WebElement("xpath:=(//*[contains(normalize-space(text()),'acking slip')])[1]"), 15, "Step 41 - Packing slip posting dialog is open"
    status = D365FO_ClickLabel("OK", "Step 42 - Click OK")
    If Not status Then Exit Sub
    D365FO_ClickLabel "OK", "Step 43 - Click OK"
    VerifyTrue D365_WaitStatusText("Delivered", 90), "Step 43 - Sales order " & salesId & " status is Delivered (was Open order)"
End Sub


'------------------------------------------------------------------------------
' TC_C21449482_CreateSalesOrderFedexPO   (TestRail C21449482 - Creation of Sales Order (STA- Fedex-PO), order to delivered)
'   TestData (all optional, defaults = the values of the case):
'     customer:S005471;item:RD-RS-LA;qty:2;requisition:abcd;delivery:Fedex-PO;origin:Email/Phone;payMethod:cash;workUser:rohita
'   Found at run time: sales order number, MAO allocation id (polled), payment amount (balance), shipment id, wave, work.
'   Reuses the helpers of C9652592 / C9652910 / C21456407 (same flow, one item line, delivery mode Fedex-PO).
'   TODO(C21449482): DATA VALIDATION REQUIRED - step 3 of the case has an empty "Select" bullet; nothing is selected for it.
'   TODO(C21449482): verify with Object Spy: delivery mode "Fedex-PO", Pack page / container dialogs, Length / Width / Height.
'   TODO(C21449482): step 26 "site / warehouse match the allocated warehouse" is checked against the order line values (as in C9652910).
'------------------------------------------------------------------------------
Sub TC_C21449482_CreateSalesOrderFedexPO(dictData)
    Dim customer, item, qty, requisition, delivery, origin, payMethod, workUser
    Dim status, salesId, alloc, shipmentId, site, wh

    customer = GetData(dictData, "customer", "S005471")
    item = GetData(dictData, "item", "RD-RS-LA")
    qty = GetData(dictData, "qty", "2")
    requisition = GetData(dictData, "requisition", "abcd")
    delivery = GetData(dictData, "delivery", "Fedex-PO")
    origin = GetData(dictData, "origin", "Email/Phone")
    payMethod = GetData(dictData, "payMethod", "cash")
    workUser = GetData(dictData, "workUser", "rohita")

    status = D365_EnsureLoggedIn()
    RunStep "Login to Dynamics 365", status
    If Not status Then Exit Sub

    ' Step 1: Accounts receivable > Orders > All sales orders
    status = D365_OpenMenuItem("SalesTableListPage", "Step 1 - Navigate to Accounts receivable > Orders > All sales orders")
    If Not status Then Exit Sub
    VerifyObjectExist D365FO_Ctl("SystemDefinedNewButton"), 15, "Step 1 - All sales orders list is displayed"

    ' Steps 2-3: New, customer, requisition, mode of delivery, sales origin, OK
    status = D365FO_ClickCtl("SystemDefinedNewButton", "New", "Step 2 - Click New")
    If Not status Then Exit Sub
    status = D365_CreateSalesOrderFull(customer, requisition, delivery, origin, "Step 3 - Create order for " & customer)
    If Not status Then Exit Sub
    salesId = D365FO_GetSalesIdFromHeader()
    VerifyTrue (salesId <> ""), "Step 3 - New sales order created for " & customer & " (order '" & salesId & "')"
    If salesId = "" Then Exit Sub

    ' Steps 4-5: Sales order lines > Add line, item + quantity; item related fields populated
    status = D365_AddSalesLine(item, qty, "Steps 4-5 - Add sales line " & item)
    If Not status Then Exit Sub
    VerifyTrue (D365FO_GetInput("InventSiteId") <> ""), "Step 5 - Item related fields (site) are populated"

    ' Step 6: column SNPOUniteMAOAllocationId visible and the allocation id populated (asynchronous: refresh until it is there)
    VerifyTrue D365_AllocationColumnVisible(15), "Step 6 - Column SNPOUniteMAOAllocationId is visible in the sales order lines grid"
    alloc = D365_WaitAllocationIds(1, 240)
    VerifyTrue (alloc <> ""), "Step 6 - MAO allocation id is populated on the line ('" & alloc & "')"
    site = D365FO_GetInputAny("InventSiteId")
    wh = D365FO_GetInputAny("InventLocationId")

    ' Steps 7-8: Sell > Confirm now (until confirmed)
    status = D365FO_ClickLabel("Sell", "Step 7 - Click Sell")
    If Not status Then Exit Sub
    status = D365_ConfirmNowUntilDone(150, "Step 8 - Click Confirm now")
    VerifyTrue status, "Step 8 - Order confirmed, Complete is available"
    If Not status Then Exit Sub

    ' Steps 9-12: Complete -> payment screen, Add, cash, balance, OK, Submit
    D365_WaitCompleteButton 90
    If Not D365FO_LabelExists("Complete", 2) Then D365FO_OpenTabWith "Complete", Array("Commerce", "Sales order", "General", "Manage")
    status = D365FO_ClickLabel("Complete", "Step 9 - Click Complete")
    If Not status Then Exit Sub
    VerifyObjectExist GetPage().WebElement("xpath:=(//*[normalize-space(text())='Payments'])[1]"), 20, "Step 9 - Payment screen is displayed"
    status = D365_PayCash(payMethod, "Steps 10-12 - Cash payment")
    If Not status Then Exit Sub

    ' Step 13: Warehouse > Release to warehouse -> wave
    status = D365FO_ClickRibbonTab("Warehouse", "Step 13 - Warehouse tab")
    If Not status Then Exit Sub
    status = D365FO_ClickLabel("Release to warehouse", "Step 13 - Release to warehouse")
    If Not status Then Exit Sub
    VerifyTrue D365_WaitWaveMessage(90), "Step 13 - Wave generated"

    ' Step 14: Shipment details
    status = D365_OpenShipmentDetails("Step 14 - Shipment details")
    VerifyTrue status, "Step 14 - Shipment details page is open"
    If Not status Then Exit Sub
    shipmentId = D365_ReadShipmentId()
    VerifyTrue (shipmentId <> ""), "Step 14 - Shipment id read at run time ('" & shipmentId & "')"
    If shipmentId = "" Then Exit Sub

    ' Steps 15-17: wave id link, select shipment, Process
    status = D365_ProcessWaveOfShipment(shipmentId, "Steps 15-17 - Process wave")
    If Not status Then Exit Sub
    VerifyTrue D365FO_WaitTextContains("rocessed", 60), "Step 17 - Wave is processed"

    ' Step 18: back to the order, Warehouse > Work details
    status = D365_BackToOrder(salesId, "Step 18 - Back to the order")
    If Not status Then
        status = D365_OpenMenuItem("SalesTableListPage", "Step 18 - All sales orders")
        If Not status Then Exit Sub
        status = D365_SelectSalesOrder(salesId, "Step 18 - Select sales order " & salesId)
        If Not status Then Exit Sub
        status = D365_EnsureOrderDetailsOpen(salesId, "Step 18 - Order details")
        If Not status Then Exit Sub
    End If
    status = D365FO_ClickLabel("Warehouse", "Step 18 - Warehouse dropdown of the Sales order lines")
    If Not status Then Exit Sub
    status = D365FO_ClickLabel("Work details", "Step 18 - Work details")
    If Not status Then Exit Sub
    VerifyObjectExist GetPage().WebElement("xpath:=(//*[@data-dyn-controlname='WHSWorkTable' or normalize-space(text())='Work'])[1]"), 20, "Step 18 - Work page is open"
    VerifyTrue D365_WaitWorkRowsStrict(420, "Step 18"), "Step 18 - Work of the order is listed (Work ID shown in the grid)"

    ' Steps 19-22: Work > Complete work, user, Validate, Complete work
    status = D365_CompleteWork(workUser, "Steps 19-22 - Complete work")
    If Not status Then Exit Sub

    ' Steps 23-24: shipment id (kept from step 14), Back
    VerifyTrue D365FO_BackToWorkPage("Step 24 - Back"), "Step 24 - Back to the Work page"
    VerifyTrue D365_WaitStatusText("Closed", 90), "Step 22 - Work status is Closed after Complete work"

    ' Steps 25-28: Pack search, profile check (site / warehouse), OK, shipment id
    status = D365_PackShipment(shipmentId, site, wh, "Steps 25-28 - Pack")
    If Not status Then Exit Sub
    ' Steps 29-37: new container, select lines, Pack, close container, weight / dimensions, OK
    status = D365_PackContainer("Steps 29-37 - Container")
    If Not status Then Exit Sub

    ' Steps 38-39: shipment id link, complete shipment (this environment names the button "Confirm shipment")
    status = D365_OpenShipmentFromPack(shipmentId, "Step 38 - Click shipment id")
    If Not status Then Exit Sub
    If D365FO_LabelExists("Complete shipment", 3) Then
        status = D365FO_ClickLabel("Complete shipment", "Step 39 - Complete shipment")
    Else
        status = D365FO_ClickLabel("Confirm shipment", "Step 39 - Complete shipment (button is named Confirm shipment)")
    End If
    If Not status Then Exit Sub
    VerifyTrue D365FO_WaitText("Shipped", 60), "Step 39 - Shipment is completed (status Shipped)"

    ' Step 40: select the sales order of this run
    status = D365_OpenMenuItem("SalesTableListPage", "Step 40 - All sales orders")
    If Not status Then Exit Sub
    status = D365_SelectSalesOrder(salesId, "Step 40 - Select sales order " & salesId)
    If Not status Then Exit Sub

    ' Steps 41-43: Pick and pack > Post packing slip, OK, OK -> Delivered
    status = D365FO_ClickTab("Pick and pack", "Step 41 - Pick and pack")
    If Not status Then Exit Sub
    status = D365FO_ClickLabel("Post packing slip", "Step 41 - Post packing slip")
    If Not status Then Exit Sub
    VerifyObjectExist GetPage().WebElement("xpath:=(//*[contains(normalize-space(text()),'acking slip')])[1]"), 15, "Step 41 - Packing slip posting dialog is open"
    status = D365FO_ClickLabel("OK", "Step 42 - Click OK")
    If Not status Then Exit Sub
    D365FO_ClickLabel "OK", "Step 43 - Click OK"
    VerifyTrue D365_WaitStatusText("Delivered", 90), "Step 43 - Sales order " & salesId & " status is Delivered (was Open order)"
End Sub
