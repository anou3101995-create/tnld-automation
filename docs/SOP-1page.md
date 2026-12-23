# SOP: TNLD daily automation

**Owner quick guide / ຄູ່ມືເຈົ້າຂອງ**

## Every day / ທຸກມື້

1. **Fill daily sheet / ໃສ່ຂໍ້ມູນ**
   - Open the current Delivery workbook.
   - Use the daily sheet for today. Enter the truck rows only in the daily table.
   - Check Truck, Refinery, Delivery No., Invoice No., Product, Quantity, Lrt30, temperature/density, dates, Remark, PO, and IM4.
   - ໃຫ້ກວດວ່າຂໍ້ມູນຈຳເປັນຄົບ ແລະ ເລກ Invoice/Delivery ບໍ່ຊ້ຳ.

2. **Save / ບັນທຶກ**
   - Press **Save** and wait until Excel finishes saving.
   - Do not edit `SUMMERY`, `Operation`, or `Transit operation to TNLD` yourself.
   - ຢ່າປິດໄຟກ່ອນ Save ສຳເລັດ.

## Run / ລະບົບເຮັດວຽກ

- At **17:40**, the local automation runs automatically.
- If the result is needed earlier, use the approved **manual webhook / Send** button.
- The system checks the data, makes a backup, updates the official files, verifies the result, and records the ledger.
- ລະບົບຈະກວດ, ສຳຮອງ, ອັບເດດ, ກວດຊ້ຳ ແລະ ບັນທຶກ. ລະບົບບໍ່ເດົາ ຫຼື ແກ້ຄ່າແທນ.

## Result / ຜົນແຈ້ງເຕືອນ

**Success / ສຳເລັດ**

- A success message shows the period and row count.
- Continue normal work. Do not rerun unless yo asks.
- ຖ້າຂຶ້ນ Success ໃຫ້ເຮັດວຽກຕາມປົກກະຕິ.

**Flag or locked / ພົບບັນຫາ ຫຼື ໄຟຖືກລັອກ**

- Do not edit the Summary or Transit files.
- Open the daily sheet and correct only the reported source value. Typical flags are a blank required field, a duplicate invoice/delivery, an invoice with the wrong number of digits, a density outlier, or Lrt30 differing from Quantity by more than 3%.
- Save the workbook, then use the manual trigger once.
- If the workbook is open with unsaved edits, save and close it before retrying.
- ຖ້າມີ Flag/Locked ໃຫ້ແກ້ສະເພາະຈຸດທີ່ແຈ້ງ, Save, ແລ້ວສົ່ງອີກຄັ້ງ. ຢ່າແກ້ໄຟປາຍທາງເອງ.

If the alert remains after one correction and retry, stop. Do not keep retrying.

## Call / ຕິດຕໍ່

Call **yo / TNLD automation support** with the alert text, daily sheet name, and source row. Do not send passwords, webhook tokens, customer data, or files through an unapproved channel.

**Never:** change a date inside a query, hardcode a new period, delete old rows, or overwrite a backup.
