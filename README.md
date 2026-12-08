# Stock planning

A bound Google Sheets script with exactly three operational tabs.

| Tab | Use |
| --- | --- |
| Full Stock Record | One dated end-of-day stock balance per factory and item, with supplier orders in P:V and each factory's current headcount in X:Y. |
| Daily Use | One row per item, factory and usage entry. Today's worker count is copied from Full Stock Record when a new entry is filled. |
| Estimated Monthly Use | The script recalculates this output from the other two tabs. |

## Install

Open a new Google Sheet, or convert the private November planning workbook to Google Sheets. Use **Extensions → Apps Script**, paste `Code.gs`, save, then run `setupStock` once. Refresh the sheet to see the **Stock planning** menu. Manual edits in the input tabs automatically refresh the forecast. Use **Stock planning → Refresh forecast** when opening on a new day without making an edit. No Advanced Sheets service is needed. The project repository contains no company data.

The private November import uses the original **Full Stock** column BB balance and daily quantities from that same tab. It treats 30 November as an end-of-day reference date. The original workbook contains separate daily figures that do not always match Full Stock, so the import does not combine the two sets. All imported rows share a temporary warehouse label because the source does not identify separate per-factory balances. Confirm the correct allocation before planning. When changing a factory key, use the same value in every input section and Daily Use.

## Operate

- Confirm or replace each imported reference balance and date before using it for live ordering. Mark **Confirmed current?** Yes once the balance and subsequent movements are reliable. Usage and receipts after the snapshot date update the balance. Snapshot-day transactions are assumed to be included already.
- Set **Current workers** once per factory in X:Y. For headcount-driven products, set **Worker-based?** Yes and enter the workforce that produced the monthly baseline. With at least seven recent days that have recorded headcounts, the model instead uses observed usage per worker. For other items it uses observed daily usage or an explicit monthly estimate. Blank usage days are ignored; enter zero for a confirmed zero-usage day.
- For an outstanding order, enter the item, quantity and expected date in P:V. Once goods arrive, fill the received quantity and actual date. If a single order is delivered across different dates, split it into shipment rows. Cancelled, undated and overdue outstanding quantities do not count as available stock. A confirmed shipment contributes only on its expected date and only within the planning horizon.
- **Order now** means the forecast hits the safety threshold within the lead time. **Urgent – expedite** means stock is projected to turn negative before a standard order can cover it. **Order qty** is computed for the next 30 days plus lead time and rounded to the pack size. The default lead and safety buffers are three days each; edit per item when known. A near-term shortage may require moving an existing delivery forward.
- Keep the workbook private. Google Sheets sharing grants visibility to the workbook; this version has no separate worker login portal.

Run `node --test forecast.test.cjs` for the offline calculation checks.

## Online web app

In the bound project, add an HTML file named **Index** and paste `Index.html`. Run `setupStock` again as the owner to bind the workbook and add these two usage audit columns without erasing records. Deploy as a Web app, executing as **Me**. To let staff access without a Google account, set access to **Anyone**, while keeping the spreadsheet itself private. Open the deployed URL as the owner to use **Admin sign in**; the deployment must supply the owner email for this check.

The admin sees **Full Stock Record**, **Daily Use** and **Estimated Monthly Use**. On **Full Stock Record** use **Staff access** to issue an individual access code for the selected factory. Send it privately and revoke it when a worker no longer needs access. Staff only see their factory’s items and the usage form. No stock or purchasing values are sent to their browser.

Admins can record dated balances, place orders and receive full shipments online. Record partial deliveries as separate shipment rows in the Sheet. **Estimated Monthly Use** lets admins update worker counts and usage estimates. Forecasts shown online are recalculated on load; use the Sheet menu to refresh its output tab after web entry.

## Current-stock view and monthly workbook import

The current web template opens directly to **Full Stock** for the authenticated spreadsheet owner. It has **Full Stock** and **Daily Use** tabs and does not display forecasts or worker counts. Use **Only myself** for this deployment; there is no separate app sign-in screen.

Select **Full Stock → Import monthly Excel**, choose the .xlsx workbook, select its stock month, and enter the factory or warehouse. Use the original workbook layout with a **Full Stock** tab, the month in C3, the real closing balance in BB and the daily quantities below the day headings. Matching saved entries and newer stock counts are retained. Different same-day quantities, same-month balances and ambiguous item matches are flagged. Import more than one factory as separate files using the corresponding factory name. The source file is processed in memory; its data stays in the private Sheet. Imported month-end balances are also retained in an archive block in **Full Stock Record**, columns AA:AF. Historical movement is not deducted again from the imported month-end balance.

### Test counts and stock alerts

Use **Full Stock → Confirm all for test** to mark valid balances with **Test count** without changing quantities or count dates. Existing live confirmations are preserved. For a live count, use **Confirm stock count**. Imported newer month-end counts require confirmation again.

Stock alerts appear on Full Stock and use recorded usage and dated incoming orders. Confirmed or test items at zero stock are flagged immediately. Timing-based alerts use at least seven recorded days in the past 35 days. Alerts stay on the page and do not send email or Telegram messages. The small catalogue images are illustrations for common product types; the remaining items use an icon.

### Alerts that follow headcount

Use **Worker count** to record current workers for the selected factory. If earlier usage rows lack headcount, optionally set the factory count that accurately represents those past rows. Use **Items by worker count** to opt items in or out. With at least seven recent usage days that have usable headcount, the alert rate is total use divided by worker-days, multiplied by current workers. If headcount data is missing or the item is opted out, alerts use actual daily factory usage. The current stock screen stays separate from the monthly forecast.
