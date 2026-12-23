# ແຜນງານລະບົບອັດຕະໂນມັດ TNLD ປະຈຳວັນ
## n8n + Power Query + ໄຟ Excel ປະຈຳວັນ (ບໍ່ເສຍ AI token ຕອນລັນ)

| ລາຍການ | ລາຍລະອຽດ |
|---|---|
| ເອກະສານ | ແຜນງານ (Project Plan) ສະບັບ 1.0 |
| ວັນທີ | 23.12.2026 |
| ຜູ້ຮັບຜິດຊອບແຜນ | yo (OpenCode) |
| ເຈົ້າຂອງວຽກ | ເຈົ້າຂອງ (Owner) |
| ເປົ້າໝາຍສຸດທ້າຍ | ເຈົ້າຂອງພຽງແຕ່ໃສ່ຂໍ້ມູນຮັບລົດປະຈຳວັນ; ລະບົບກວດ, ບັນທຶກ, ຄິດໄລ່, ອັບເດດ Excel ແລະ ສຳເນົາໃຫ້ອັດຕະໂນມັດ ໂດຍບໍ່ເອີ້ນ AI/LLM ແລະ ບໍ່ເສຍ token |
| ເຄື່ອງມືຫຼັກ | n8n (ຕົວຈັດການ), Power Query (ກວດ/ລາຍງານ), Python Worker + Excel COM (ມືຂຽນ Excel), SQLite/CSV (ບັນທຶກ), Excel 2021 (ເອກະສານທາງການ) |
| ເວລາລວມປະເມີນ | 14 ມື້ເຮືອດວຽກ (~3 ອາທິດ), ລວມທົດສອບແລະສົ່ງມອບ |

---

## 1. ສະຫຼຸບສຳລັບຜູ້ຕັດສິນ

ລະບົບນີ້ແມ່ນ **ລະບົບອັດຕະໂນມັດແບບກົດແນ່ນອນ (rule-based)** ບໍ່ແມ່ນ AI. ເມື່ອເຈົ້າຂອງໃສ່ຂໍ້ມູນຮັບລົດໃນ sheet ປະຈຳວັນ ແລ້ວກົດບັນທຶກ, ລະບົບຈະເຮັດວຽກຕາມເວລາ (ຄ່າເລີ່ມຕົ້ນ 17:40) ຫຼື ກົດສັ່ງດ້ວຍມືໄດ້:

1. **n8n** ເປັນຕົວຈັດການ/ນັດໝາຍເວລາ: ກວດວ່າມີ sheet ໃໝ່, ເອີ້ນງານ, ຮັບຜົນ, ແຈ້ງເຕືອນ ແລະ ຢຸດຢ້າງປອດໄພເມື່ອມີບັນຫາ.
2. **Power Query** ເປັນຊັ້ນອ່ານ/ກວດຂໍ້ມູນ ແລະ ເຮັດລາຍງານ/ກວດຊ້ຳ-ກວດຜິດປົກກະຕິ (Refresh ໄດ້). Power Query **ບໍ່ແມ່ນບ່ອນເກັບຂໍ້ມູນ** ແລະ **ຂຽນແກ້ຮູບແບບ/merge/ສູດໃນ sheet ອັດຕະໂນມັດບໍ່ໄດ້**.
3. **Python Worker** ເປັນ “ມື” ຂອງລະບົບ: ສຳຮອງໄຟ, ອ່ານ daily sheet, ເພີ່ມແຖວໃນ `SUMMERY`, ໃສ່ `Operation`, ໃຫ້ Excel recalc, ຄັດຜົນໄປ `Transit operation to TNLD`, ຈັດຮູບແບບ/merge/ສີ ແລະ sync ສຳເນົາ. ຂຽນເປັນໂຄ້ດຄົງທີ່ ບໍ່ມີ LLM ຈຶ່ງບໍ່ເສຍ token.
4. **SQLite + CSV** ເປັນທະບຽນ/ບັນທຶກການເຮັດວຽກ (audit/ledger) ແລະ ແຫຼ່ງຂໍ້ມູນໃຫ້ Power Query. Excel ຍັງເປັນເອກະສານທາງການຕົວຈິງ.

> **ຂໍ້ສຳຄັນດ້ານເຕັກນິກ:** n8n ກັບ Power Query ຢ່າງດຽວຂຽນແກ້ໄຟ Excel ທີ່ມີ merge, ສີ, ສູດ ແລະ ຕ້ອງ recalc ແບບດຽວກັນກັບວຽກປະຈຳວັນບໍ່ໄດ້. ຈຶ່ງຕ້ອງມີ Python Worker ເປັນຕົວຂຽນ Excel; n8n ແລະ Power Query ຈະເຮັດໜ້າທີ່ຂອງຕົນຢ່າງຊັດເຈນ.

---

## 2. ຈຸດປະສົງ ແລະ ຜົນທີ່ຈະໄດ້

### 2.1 ຈຸດປະສົງ
- ຫຼຸດວຽກຂອງເຈົ້າຂອງຈາກ “ອັບເດດ Excel ຫຼາຍຂັ້ນຕອນ” ເຫຼືອພຽງ **ໃສ່ຂໍ້ມູນຮັບລົດໃນ sheet ປະຈຳວັນ ແລ້ວບັນທຶກ**.
- ລະບົບກວດຄວາມຄົບຖ້ວນ ແລະ ຄວາມຜິດປົກກະຕິກ່ອນຂຽນ, ບໍ່ເດົາຕົວເລກ ແລະ ບໍ່ແກ້ຂໍ້ມູນເອງໂດຍບໍ່ແຈ້ງ.
- ອັບເດດໄຟ Delivery, ໄຟຄິດໄລ່ Transit ແລະ ສຳເນົາໃນວຽກ (ວຽງຈັນ/ວຽກ) + OPENBOT ໃຫ້ກົງກັນອັດຕະໂນມັດ.
- ບໍ່ເສຍ AI token ຕອນລະບົບເຮັດວຽກປະຈຳວັນ; ບໍ່ຕ້ອງມີ AI ອ່ານ Excel ທຸກມື້.
- ມີທະບຽນ, backup, log ແລະ ລາຍງານກວດສອບທີ່ຕາມຍ້ອນຫຼັງໄດ້.

### 2.2 ຜົນສົ່ງມອບ (Deliverables)
| # | ຜົນສົ່ງມອບ | ລາຍລະອຽດ |
|---|---|---|
| D1 | ແບບຟອມ/ແມ່ແບບ daily sheet ມາດຕະຖານ | ໃຊ້ໂຄງສ້າງ daily sheet ປັດຈຸບັນ (ຫົວຕາຕະລາງແຖວ 5, ຂໍ້ມູນແຖວ 6 ລົງໄປ, ຄໍລຳ A–T) ບໍ່ປ່ຽນຮູບແບບເດີມ; ເພີ່ມ/ຄົງ data validation ພື້ນຖານໄດ້ |
| D2 | Python Worker (TNLD Auto) | ໂຄ້ດອັດຕະໂນມັດອັບເດດ Delivery → Operation → Transit → sync ສຳເນົາ ພ້ອມ backup/verify |
| D3 | ທະບຽນ SQLite + `register.csv` | ບັນທຶກແຕ່ລະ batch/ແຖວ/ສະຖານະ/ຂໍ້ຜິດປົກກະຕິ/row mapping; CSV ໃຫ້ Power Query ອ່ານ |
| D4 | ໄຟລາຍງານ Power Query | `TNLD_Auto_Report.xlsx` ມີ query ອ່ານ daily/register, ກວດຊ້ຳ/ວ່າງ/ຜິດປົກກະຕິ, ສະຫຼຸບລາຍມື້-ລາຍເດືອນ, Refresh ໄດ້ |
| D5 | n8n Workflow | Workflow ຈັດການເວລາ 17:40 + ປຸ່ມສັ່ງດ້ວຍມື (webhook) + ເອີ້ນ Worker + ຮັບຜົນ/ແຈ້ງເຕືອນ + retry/alert |
| D6 | ຄູ່ມືສັ້ນ + ຜົນທົດສອບ | SOP 1 ໜ້າ, ຜົນ UAT/shadow run, ແຜນ rollout ແລະ ການປິດ routine AI ເກົ່າ |
| D7 | ບ່ອນເກັບ log/backup | `backups/`, `logs/`, `data/` ພາຍໃນໂຟນເດີ `Shared\TNLD-Automation` |

---

## 3. ສະຖານະປັດຈຸບັນ ແລະ ບັນຫາທີ່ແຜນນີ້ແກ້

### 3.1 ຂະບວນການປັດຈຸບັນ (ທີ່ເຮັດດ້ວຍມື/AI)
1. ເຈົ້າຂອງໃສ່ຂໍ້ມູນຮັບລົດໃນ daily sheet ຂອງ `TNLD DELIVERY NUMBER DECEMBER 2026.xlsx`.
2. ອັບເດດ `SUMMERY 01-31.12.2026` ໂດຍຮຽນແບບແຖວເກົ່າ: ສີແດງ `REGULAR/REGULAR91`, ສີເທົາ `Gasoil`, merge Refinery/PO/IM4/Date ຕາມກຸ່ມ.
3. ບໍ່ມີ daily PTT-LAO ໃໝ່ ⇒ `SUMMERY PTTLAO` ບໍ່ປ່ຽນ (ຖ້າມີຕ້ອງເພີ່ມແຍກ).
4. ປ້ອນຄ່າໃສ່ `Operation` ຂອງ `TNLD Transit 01-31,12, 2026.xls`, ຮັກສາສູດເກົ່າໂດຍສະເພາະຄໍລຳ V, ເປີດ Calculation Automatic (-4105), recalc.
5. ຄັດຜົນທີ່ຄິດໄລ່ແລ້ວໄປ `Transit operation to TNLD` ແຖວຖັດໄປ: date merge ຕາມວັນ, Supply Point merge ຕາມສະຖານີພາຍໃນວັນ, ຮູບແບບ/ຂອບ 27pt ຄືເກົ່າ.
6. Sync ສຳເນົາໄປ `ວຽກ\2 transit 2026` ແລະ `OPENBOT`, ສຳຮອງໄຟເກົ່າ.
7. ລາຍງານໃຫ້ເຈົ້າຂອງ + ຊີ້ບອກຄ່າຜິດປົກກະຕິ (ເຊັ່ນ 21.12.2026 ຖັງ 70-2888/70-2889 Lrt30 = 71,713 ແຕ່ Quantity = 42,000).

### 3.2 ຂໍ້ຈຳກັດທີ່ພົບ
- ຕ້ອງໃຊ້ Excel ເປີດ/COM ເພື່ອຮັກສາ merge, ສີ, ສູດ ແລະ recalc; ຂຽນທັບໄຟທີ່ Excel ເປີດຢູ່ບໍ່ໄດ້.
- Daily sheet ມີການ merge ໃນ E/R/S/T ແລະ ບາງຄັ້ງມີຄໍລຳ/ຫົວຕາຕະລາງຕ່າງເລັກນ້ອຍ (ເຊັ່ນ ` TNLD 19.12.2026 UCS ` ມີຄໍລຳ `tank` ແຖມ) ຈຶ່ງຕ້ອງອ່ານຫົວຕາຕະລາງແບບຍືດຫຍຸ່ນ ແລະ ຢຸດຖ້າໂຄງສ້າງບໍ່ຄື.
- ຂໍ້ມູນຕົ້ນສະບັບມີຄ່າຜິດປົກກະຕິ/ພິມຜິດ (Lrt30 71,713; density 0.8321 ປົນ 0.8231; ໃບບິນ 9 ຫຼັກ; ໃບບິນຊ້ຳ; No.5 ຊ້ຳ) ⇒ ລະບົບຕ້ອງ flag ແລະ ບໍ່ແກ້ເອງ.
- ການຮັກສາ token: ປັດຈຸບັນມີ routine OpenBot 17:40 ທີ່ໃຊ້ AI; ແຜນນີ້ຈະປ່ຽນໃຫ້ n8n ຮັບໜ້າທີ່ນັດໝາຍເວລາ ແລະ ປິດ routine AI ຫຼັງຈາກຜ່ານ shadow run.

---

## 4. ບົດບາດຂອງແຕ່ລະເຄື່ອງມື (ໃຊ້ຮ່ວມກັນແນວໃດ)

| ຊັ້ນ | ເຄື່ອງມື | ໜ້າທີ່ | ບໍ່ເຮັດ |
|---|---|---|---|
| 1. ຂໍ້ມູນເຂົ້າ | Excel 2021 + daily sheet | ເຈົ້າຂອງໃສ່ຂໍ້ມູນຮັບລົດປະຈຳວັນ (No., loss/again, Truck, Refinery, Delivery, Invoice, Product, Qty, Lrt30, Temp/Den, ວັນທີ, PO/IM4) | ບໍ່ປ່ຽນ layout/ສູດເກົ່າ; ບໍ່ໃຫ້ AI ປ້ອນແທນ |
| 2. ຈັດການ/ເວລາ | n8n (local self-hosted ເທິງ PC ນີ້) | Schedule 17:40, manual webhook, ເອີ້ນ Worker, ອ່ານ JSON ຜົນ, retry/alert, ແຈ້ງ Telegram/Email/log | ບໍ່ຂຽນ Excel ໂດຍກົງ; ບໍ່ເກັບຂໍ້ມູນຫຼັກ |
| 3. ມືຂຽນ Excel | Python Worker (`tnld_auto.py`) + pywin32 COM | ສຳຮອງ, ອ່ານ daily, ເພີ່ມ SUMMERY, ໃສ່ Operation, recalc, ຄັດໄປ Transit, ຮູບແບບ/merge/ສີ, sync ສຳເນົາ, verify | ບໍ່ເດົາຄ່າ; ບໍ່ແຕະແຖວເກົ່າ; ບໍ່ຂຽນທັບໄຟທີ່ເປີດບໍ່ບັນທຶກ |
| 4. ກວດ/ລາຍງານ | Power Query ໃນ `TNLD_Auto_Report.xlsx` | ອ່ານ daily sheets/`register.csv` → ຕາຕະລາງສະອາດ, ກວດຊ້ຳ/ວ່າງ/ຜິດປົກກະຕິ, pivot/dashboard ລາຍມື້-ເດືອນ, Refresh ດ້ວຍມື/ເປີດໄຟ | ບໍ່ແກ້ໄຟ TNLD ຕົ້ນສະບັບ; ບໍ່ເປັນຖານຂໍ້ມູນຫຼັກ |
| 5. ທະບຽນ/ບັນທຶກ | SQLite `tnld_register.db` + `register.csv` + `logs/` | ບັນທຶກ batch, source row, row mapping, flags, ຜົນ verify, backup path, ກັນສຳເລັດຊ້ຳ (idempotency) | ບໍ່ແທນ Excel ທາງກົດໝາຍ |
| 6. ເອກະສານທາງການ | Delivery Excel + Transit Excel + ສຳເນົາ | ໄຟທີ່ເຈົ້າຂອງ/ບໍລິສັດໃຊ້ຈິງ; ຮູບແບບ ແລະ ສູດເກົ່າຄົງເດີມ | ບໍ່ປ່ຽນ template |

### 4.1 ເປັນຫຍັງຕ້ອງມີ Worker ນຳ?
- **Power Query** ເປັນເຄື່ອງມື ETL ທາງດຽວ (ອ່ານ → ແປງ → ສະແດງ): ອ່ານຈາກໄຟ/ຖານຂໍ້ມູນ, ແຕ່ບໍ່ສາມາດຂຽນແຖວໃໝ່ໃສ່ `SUMMERY` ແບບຮັກສາ merge/ສີ/ສູດ ຫຼື ສັ່ງ Excel recalc ແລະ ຄັດຜົນໄປ Transit ໄດ້.
- **n8n** ເປັນຕົວຈັດການ workflow: ສາມາດເອີ້ນ script/HTTP/ຖານຂໍ້ມູນ ແຕ່ບໍ່ມີ node ສຳລັບແກ້ Excel ແບບ cell-level ທີ່ມີ merge/format/recalc. ຖ້າໃຊ້ n8n ຢ່າງດຽວຈະຕ້ອງເຂຽນໂຄ້ດຢູ່ກັບ Execute Command ຢູ່ດີ.
- ດັ່ງນັ້ນສະຖາປັດຕະຍະກຳທີ່ເໝາະສົມທີ່ສຸດ: **n8n Orchestrator + Power Query Audit/Report + Python Worker Excel + SQLite/CSV Ledger**. ບໍ່ໃຊ້ Docker ເພາະເຄື່ອງນີ້ບໍ່ມີ Docker; ຕິດຕັ້ງ n8n ແບບ npm local ເທິງ Node v26.13.1 (n8n 2.50.x ຮຽກ Node ≥24) ໄດ້. Excel ທີ່ມີແມ່ນ Office 2021 (16.0.14334) ມີ Power Query ໃນຕົວຢູ່ແລ້ວ.

---

## 5. ສະຖາປັດຕະຍະກຳລະບົບ

```mermaid
flowchart LR
    A["ເຈົ້າຂອງ<br/>ໃສ່ຂໍ້ມູນຮັບລົດ<br/>daily sheet"] --> B["n8n local<br/>Schedule 17:40<br/>+ ປຸ່ມສັ່ງດ້ວຍມື"]
    B --> C["Python Worker<br/>precheck + lock/saved check"]
    C -->|"ຜ່ານ"| D["Backup ໄຟເກົ່າ"]
    D --> E["ຂຽນ SUMMERY<br/>Delivery.xlsx"]
    E --> F["ໃສ່ Operation<br/>recalc ສູດເກົ່າ"]
    F --> G["ຄັດຜົນໄປ<br/>Transit operation to TNLD<br/>+ ຮູບແບບ/merge"]
    G --> H["Sync ສຳເນົາ<br/>ວຽກ + OPENBOT"]
    H --> I["Verify ຈາກໄຟທີ່ບັນທຶກ<br/>reopen read-only"]
    I --> J["SQLite + register.csv<br/>+ logs"]
    C -->|"ບໍ່ຜ່ານ/ມີ flag"| K["ຢຸດ ແລະ ແຈ້ງເຕືອນ<br/>ເຈົ້າຂອງແກ້ຂໍ້ມູນ"]
    I -->|"ຜ່ານ"| L["ແຈ້ງຜົນສຳເລັດ<br/>+ link/row count"]
    I -->|"ບໍ່ຜ່ານ"| K
    J --> M["Power Query<br/>TNLD_Auto_Report.xlsx<br/>ກວດ ແລະ ລາຍງານ"]
    A -. "ອ່ານກວດກ່ອນ/ຫຼັງ" .-> M
```

### 5.1 ໂຄງສ້າງໂຟນເດີ (ທີ່ຈະສ້າງ)
```
C:\Users\Lenovo\OpenBot\Shared\TNLD-Automation\
├─ config.json                 # path ໄຟ, ເວລາ, ກົດ flag
├─ worker\tnld_auto.py         # CLI: status | precheck | run | verify | export
├─ worker\tnld_lib\            # excel, daily, delivery, transit, verify, store
├─ tests\                      # ທົດສອບ replay ຂໍ້ມູນ 21–23.12.2026 ສຳເລັດ
├─ data\tnld_register.db       # SQLite ledger
├─ data\register.csv           # ສຳລັບ Power Query
├─ reports\TNLD_Auto_Report.xlsx
├─ n8n\tnld-daily-workflow.json
├─ backups\YYYYMMDD-HHMMSS\
├─ logs\YYYY-MM-DD.log
└─ docs\SOP-1page.pdf / .md
```

---

## 6. ການເກັບຂໍ້ມູນ ແລະ ບົດບາດຂອງ Power Query

### 6.1 ຫຼັກການເກັບຂໍ້ມູນ 3 ຊັ້ນ
1. **Excel ທາງການ** (source of truth ສຳລັບເອກະສານ): ໄຟ Delivery ແລະ Transit ຍັງເປັນໄຟຫຼັກທີ່ຄົນໃຊ້ ແລະ ພິມ/ສົ່ງຕໍ່. ບໍ່ປ່ຽນໂຄງສ້າງ, ບໍ່ປ່ຽນສູດ.
2. **SQLite + CSV** (ledger ບັນທຶກ): ທຸກແຖວທີ່ລະບົບອ່ານ/ຂຽນ ຖືກບັນທຶກເປັນແຖວປົກກະຕິ (normalized) ພ້ອມ batch_id, source sheet/row, ສະຖານະ, flag, ແຖວປາຍທາງໃນ Summary/Operation/Transit, backup path, ເວລາ. ຖ້າ run ຊ້ຳ ຈະບໍ່ເພີ່ມແຖວຊ້ຳ.
3. **Power Query report** (ຊັ້ນອ່ານ): ອ່ານຈາກ `register.csv` ແລະ/ຫຼື daily sheets ໂດຍກົງ ເພື່ອເຮັດ dashboard/ກວດສອບ. ບໍ່ຂຽນກັບໄປ Excel ຕົ້ນສະບັບ.

### 6.2 ຕາຕະລາງ Ledger ຫຼັກ (ຂໍ້ມູນທີ່ຈະເກັບ)
`daily_rows`:
- `batch_id`, `run_at`, `source_workbook`, `source_sheet`, `source_row`, `source_fingerprint`
- `truck`, `refinery`, `delivery_no`, `invoice_no`, `product`, `quantity_l`, `lrt30_l`, `temp_orig`, `den_orig`, `loaded_date`, `received_date`, `temp_recv`, `den_recv`, `remark`, `po`, `im4`, `date_s`
- `status` (`pending|written|verified|flagged|failed`), `flags_json`, `summary_row`, `operation_row`, `transit_row`

`batches`:
- `batch_id`, `trigger` (`n8n_schedule|webhook_manual|cli`), `started_at`, `finished_at`, `status`, `rows_in`, `rows_added`, `backup_paths`, `verify_ok`, `message`

### 6.3 Power Query ຈະເຮັດຫຍັງແທ້ໆ
- `qDailyPreview`: ອ່ານທຸກ sheet ທີ່ຊື່ຂຶ້ນຕົ້ນ `TNLD ` ໃນໄຟ Delivery, ຂ້າມແຖວຫົວ 1–4, ໃຊ້ແຖວ 5 ເປັນ header, ຕື່ມຄ່າ merge ລົງລຸ່ມ (Refinery, PO, IM4, Date), ແລ້ວເຮັດໃຫ້ເປັນຕາຕະລາງດຽວ.
- `qRegister`: ອ່ານ `data\register.csv` ຈາກ SQLite export.
- `qChecks`: ກວດຄ່າວ່າງ, ຊ້ຳ (Invoice/Delivery), ອັດຕາສ່ວນ Lrt30/Quantity ຜິດປົກກະຕິ, ຄວາມໜາແນ່ນ outlier, ວັນທີ/ສິນຄ້າບໍ່ຖືກ.
- `qDailySummary`: ສະຫຼຸບລາຍມື້: ຈຳນວນຖັງ, ລິດຕາມ Quantity, ລິດ Lrt30, loss/gain, ຈຳນວນ flag; pivot ຕາມວັນ/ refinery/ສິນຄ້າ.
- `qReconcile`: ທຽບ Daily vs Ledger vs Summary ຈຳນວນແຖວ/ຍອດ (reconciliation) ເພື່ອໃຫ້ເຫັນທັນທີວ່າມີແຖວຕົກຫຼືບໍ່.
- Refresh: ຕັ້ງ Refresh on Open ແລະເພີ່ມປຸ່ມ/macro ບໍ່ຈຳເປັນ; n8n ສາມາດເອີ້ນ Worker ໃຫ້ export CSV ແລ້ວ Power Query refresh ເມື່ອເປີດໄຟ.
- **ຂໍ້ຈຳກັດ:** Power Query ບໍ່ສາມາດຂຽນເຂົ້າ SQLite ໂດຍກົງໄດ້ (ຕ້ອງຜ່ານ CSV/Excel ຫຼື connector ODBC ພິເສດ); ແຜນນີ້ໃຊ້ CSV ເປັນຂົວງ່າຍ ແລະ ຟຣີ.

---

## 7. ຂະບວນການເຮັດວຽກປະຈຳວັນ (To-be)

### 7.1 ຝ່າຍເຈົ້າຂອງ (ພຽງຂັ້ນຕອນດຽວ)
1. ເປີດ `TNLD DELIVERY NUMBER DECEMBER 2026.xlsx`.
2. ສ້າງ/ໃຊ້ daily sheet ວັນນັ້ນ ຕາມແມ່ແບບ (ຊື່ `TNLD DD.MM.YYYY <ສະຖານີ>`), ໃສ່ຂໍ້ມູນຮັບລົດແຕ່ລະຖັງແຖວລຸ່ມລົງມາ ຫົວຕາຕະລາງແຖວ 5.
3. ກົດ **Save** (ບໍ່ຕ້ອງແກ້ SUMMERY/Transit ເອງ). ຖ້າຢາກໃຫ້ລະບົບເຮັດທັນທີ ກົດປຸ່ມ “ສົ່ງຂໍ້ມູນ” (webhook ຂອງ n8n) ຫຼືລໍ 17:40.
4. ຖ້າມີ flag/ແຈ້ງເຕືອນ ໃຫ້ກວດຄ່າໃນ daily sheet, ແກ້, ບັນທຶກ ແລ້ວກົດສົ່ງຄືນ.

### 7.2 ຝ່າຍລະບົບ (ອັດຕະໂນມັດ 100%)
1. **Trigger**: n8n Schedule 17:40 (ຫຼື manual webhook/ປຸ່ມ). ຖ້າ PC ປິດຢູ່ 17:40 ⇒ n8n ເລີ່ມວຽກຕໍ່ເມື່ອເປີດເຄື່ອງ (missed schedule catch-up).
2. **Precheck**: Worker ກວດວ່າ:
   - daily sheet ໃໝ່/ມີແຖວໃໝ່ ທີ່ຍັງບໍ່ໄດ້ບັນທຶກໃນ ledger;
   - ໄຟ Excel ຖືກບັນທຶກແລ້ວ (Saved) ແລະ ບໍ່ມີການແກ້ຄ້າງ; ຖ້າເປີດຄ້າງ/ບໍ່ saved ⇒ ບໍ່ຂຽນ, ແຈ້ງເຕືອນໃຫ້ Save ກ່ອນ;
   - ຫົວຕາຕະລາງ/ຄໍລຳຄົບ, ບໍ່ມີຄ່າວ່າງໃນຊ່ອງຈຳເປັນ, ສິນຄ້າຢູ່ໃນລາຍການ (`Gasoil`, `REGULAR`, `REGULAR91`), ວັນທີຖືກຮູບແບບ, ຕົວເລກຖືກຕ້ອງ;
   - flags: Lrt30 ຕ່າງ Qty ເກີນເກນ (ເຊັ່ນ >3%), density ຜິດປົກກະຕິ, ໃບບິນ/ສົ່ງຊ້ຳ, ເລກ No. ຊ້ຳ.
3. **Gate**: ຖ້າມີ flag ທີ່ຕ້ອງຄົນຢືນຢັນ ⇒ ຢຸດ batch ນັ້ນ, ບັນທຶກ `flagged`, ສົ່ງແຈ້ງເຕືອນພ້ອມລາຍລະອຽດແຖວ/ຄ່າ. ບໍ່ແກ້ ແລະ ບໍ່ເດົາຄ່າແທນ.
4. **Backup**: ກ່ອນແກ້ ທຸກໄຟທີ່ຈະຂຽນ (Delivery, Transit, ສຳເນົາ) ສຳຮອງໄປ `backups\YYYYMMDD-HHMMSS\` ພ້ອມ sha256.
5. **Excel write (Worker)**:
   - Delivery: ເພີ່ມແຖວໃໝ່ຕໍ່ຈາກແຖວຂໍ້ມູນສຸດທ້າຍໃນ `SUMMERY 01-31.12.2026`; copy ຮູບແບບແຖວອ້າງອີງເກົ່າ, ໃສ່ຄ່າ, ຕັ້ງສີ G ແດງ `FFFF0000` ສຳລັບ REGULAR/REGULAR91 ຫຼື ເທົາ `A6A6A6` ສຳລັບ Gasoil, merge D/Q/R/S ຕາມກຸ່ມ (Refinery, PO, IM4, Date), ຄືນ template merges ທີ່ເຫຼືອ. ຖ້າມີ daily PTTLAO ໃໝ່ ຈຶ່ງເຮັດ `SUMMERY PTTLAO` ຕາມກົດດຽວກັນ; ຖ້າບໍ່ມີບໍ່ປ່ຽນ.
   - Transit: ສຳຮອງ ແລ້ວໃສ່ຄ່າ `Operation` ແຖວຖັດໄປ (A truck, B Regular91/Gasoil + ສີ, C qty, D Lrt30, F temp orig, G den orig, L loss/again, N temp recv, O den recv, H–K = OK ຕາມແຖວເກົ່າ); ຄົງສູດເກົ່າ ແລະ ປະເພດ Calculation Automatic (-4105); recalc; ອ່ານຜົນ A–X; ເພີ່ມແຖວ `Transit operation to TNLD` ຄໍລຳ 2–25 ຈາກ Operation, DATE col A ຕາມ SUMMERY S, Supply Point col Z ຕາມ Refinery/ການ map ທີ່ຮູ້ຈັກ (`Thailoil` → `Thai Oil`, `PTTGC` ຄົງຕາມ source); row height 27pt, copy style ແຖວອ້າງອີງ, ຂອບ medium ຕາມວັນ/ດ້ານ Z, thin grid ພາຍໃນ; merge A ຕໍ່ວັນ, merge Z ຕໍ່ supply run ພາຍໃນວັນເທົ່ານັ້ນ.
   - ບໍ່ແຕະ `PTT-LAO` ຖ້າບໍ່ມີຂໍ້ມູນໃໝ່ ແລະ ບໍ່ແຕະແຖວເກົ່າ.
6. **Save & Sync**: ບັນທຶກຜ່ານ Excel COM, ປິດ/ປະໄວ້ຕາມສະຖານະ, sync ໄຟສຸດທ້າຍໄປສຳເນົາໃນວຽກ ແລະ OPENBOT ຫຼັງສຳຮອງເກົ່າ.
7. **Verify**: ເປີດໄຟທີ່ບັນທຶກແລ້ວແບບ read-only (hidden Excel instance) ຫຼື ອ່ານຜ່ານ copy: ກວດຈຳນວນແຖວ, ຄ່າ 19/19 ກົງ Operation, ແຖວເກົ່າບໍ່ປ່ຽນ, ສູດ V ເກົ່າຄົງ, calc automatic, ສຳເນົາ sha256 ກົງກັນ. ບໍ່ຜ່ານ ⇒ ຢຸດ, rollback ຈາກ backup ແລະ alert.
8. **Notify + Ledger**: ອັບເດດ SQLite/CSV/log, ສົ່ງຂໍ້ຄວາມສຳເລັດ (ຈຳນວນແຖວ/ວັນທີ/flag) ຫຼື ຜິດພ້ອມສາເຫດ.

### 7.3 ການຈັດການເມື່ອມີບັນຫາ
| ສະຖານະ | ການກະທຳ |
|---|---|
| ບໍ່ມີ daily sheet ໃໝ່ | ບໍ່ເຮັດຫຍັງ, log “no new data”, ບໍ່ແຈ້ງລົບກວນ (ຫຼືສົ່ງ heartbeat ຕາມຕັ້ງຄ່າ) |
| ມີແຖວໃໝ່ ແຕ່ flag ຂໍ້ມູນ | ຢຸດ batch, ບັນທຶກ flags, ແຈ້ງເຈົ້າຂອງໃຫ້ແກ້, ບໍ່ຂຽນ Excel |
| ໄຟ Excel ເປີດຄ້າງ/ບໍ່ saved | ບໍ່ຂຽນ; ແຈ້ງໃຫ້ Save/ປິດ ແລ້ວ trigger ຄືນ |
| Save/COM error | retry ຈຳກັດ, ຖ້າຍັງບໍ່ໄດ້ ⇒ rollback ຈາກ backup, alert, ບໍ່ປະໄວ້ສະຖານະເຄິ່ງ |
| ກວດ verify ບໍ່ຜ່ານ | rollback ທັງ Delivery/Transit/ສຳເນົາ ຈາກ backup, alert ສູງສຸດ |
| ມີແຖວໃໝ່ຖືກເພີ່ມໃສ່ sheet ເກົ່າທີ່ເຄີຍປະມວນຜົນແລ້ວ | ກວດຫາວ່າແຖວເກົ່າຄືເດີມ; ຖ້າແຖວເກົ່າປ່ຽນ ⇒ flag ໃຫ້ຄົນກວດ, ບໍ່ auto-append; ຖ້າແຕ່ເພີ່ມຕໍ່ທ້າຍ ⇒ ປະມວນຜົນສະເພາະແຖວໃໝ່ |

---

## 8. ການອອກແບບ n8n Workflow

### 8.1 Workflow ຫຼັກ: `TNLD Daily Auto`
| ລຳດັບ | Node | ໜ້າທີ່ |
|---|---|---|
| 1 | Schedule Trigger | 17:40 ທຸກມື້ (ປັບໄດ້) + Catch-up ຕອນເລີ່ມ n8n ຖ້າຂ້າມເວລາ |
| 2 | Manual Trigger + Webhook | ປຸ່ມ/URL ກົດສັ່ງດ້ວຍມື (ເຊັ່ນ `/webhook/tnld-run`) ພ້ອມ token ປ້ອງກັນ |
| 3 | Execute Command: `python tnld_auto.py precheck --json` | ກວດສະຖານະ ແລະ ຂໍ້ມູນໃໝ່; ສົ່ງອອກ JSON |
| 4 | IF / Switch | `status = ok` ຫຼື `no_new` ຫຼື `flag` ຫຼື `locked` |
| 5 | Execute Command: `python tnld_auto.py run --json` | ເຮັດວຽກເຕັມ (backup → write → recalc → append → sync → verify → ledger) |
| 6 | Execute Command: `python tnld_auto.py verify --json` | ຢືນຢັນຈາກໄຟທີ່ບັນທຶກ (Worker run ກໍ່ verify ໃນຕົວແລ້ວ; node ນີ້ເປັນການກວດຊ້ຳອິດສະລະ) |
| 7 | Notify | ສຳເລັດ: ສົ່ງ log + (option) Telegram/Email; ຜິດ/flag: ຂໍ້ຄວາມລະອຽດ + ໃຫ້ແກ້ |
| 8 | Error Trigger Workflow | ດັກ error ທຸກ node, ບັນທຶກ log, ແຈ້ງເຕືອນ |

### 8.2 ການຕິດຕັ້ງ n8n ເທິງ PC ນີ້
- ຕິດຕັ້ງແບບ local npm (ບໍ່ໃຊ້ Docker) ໃສ່ໂຟນເດີຂອງລະບົບ, ຕັ້ງ `N8N_HOST=127.0.0.1`, `N8N_PORT=5678`, ຂໍ້ມູນຖານຂໍ້ມູນ SQLite ພາຍໃນເຄື່ອງ, ເປີດໃຊ້ basic auth.
- ລົງທະບຽນ Windows Service ຫຼື Task Scheduler ໃຫ້ n8n ເລີ່ມຕອນ boot ແລະ ຟື້ນຄືນອັດຕະໂນມັດຖ້າຢຸດ (ສຳລັບ Community Edition ຟຣີ).
- ບໍ່ເປີດ port ອອກອິນເຕີເນັດ; ຖ້າຕ້ອງການ webhook ຈາກມືຖື ໃຫ້ໃຊ້ tunnel/cloudflared ພ້ອມ token ຫຼື ໃຊ້ແບບ localhost ກ່ອນ.
- ສຳຮອງ `n8n_data` (workflow + credentials) ອັດຕະໂນມັດທຸກມື້.

### 8.3 ການປິດ routine AI ເກົ່າ
- ປັດຈຸບັນມີ OpenBot routine 17:40 (`20e0f594-c6b5-4c0e-978e-e036cc3236c9`) ທີ່ໃຊ້ AI ແລະ token.
- ແຜນ: ລະຫວ່າງ shadow run ໃຫ້ n8n ແລະ routine ເຮັດຄູ່ກັນຄົນລະເຄິ່ງ (ກວດສອບ); ເມື່ອຜົນກົງກັນ 3 ມື້ຕິດ ⇒ **ປິດ routine AI** ແລະ ໃຫ້ n8n ເປັນຜູ້ດຽວທີ່ trigger. ຫຼັງຈາກນັ້ນຄ່າ token ປະຈຳວັນ = 0.

---

## 9. ການອອກແບບສຳລັບເດືອນ ແລະ ປີຖັດໄປ (Month / Year Rollover Design)

> ຫຼັກການ: **ບໍ່ hardcode ເດືອນ 12 ຫຼື ປີ 2026 ໃນໂຄ້ດ**. ທຸກ path, ຊື່ sheet, ແຖວເລີ່ມ, ເລກ serial ແລະ ງວດເດືອນ ໃຫ້ອ່ານຈາກ `config.json` + ທະບຽນ SQLite ເພື່ອໃຫ້ເດືອນໃໝ່/ປີໃໝ່ເຮັດວຽກໄດ້ໂດຍບໍ່ແກ້ໂຄ້ດ.

### 9.1 ການກຳນົດງວດ (Period)
- `period = YYYY-MM` ອີງຕາມ **ວັນທີໃນແຖວຂໍ້ມູນ (Received date / Summary S)** ບໍ່ແມ່ນວັນທີຂອງເຄື່ອງ ຫຼື ຊື່ sheet ຢ່າງດຽວ.
- ຖ້າແຖວໃນ daily sheet ຂ້າມເດືອນ/ປີ (ເຊັ່ນ Loaded 31.12.2026 ແຕ່ Received/Date 01.01.2027) ⇒ ຈັດເຂົ້າເດືອນ/ປີຕາມ S; ຖ້າ daily sheet ດຽວມີຫຼາຍ period ⇒ ແຍກ batch ຕາມ period ອັດຕະໂນມັດ ແລະ ຂຽນໄຟຕາມ period ນັ້ນໆ; ຖ້າວັນທີບໍ່ຊັດເຈນ ⇒ ຢຸດ ແລະ alert.
- ໂຄງ config ຕົວຢ່າງ:
```json
{
  "active_period": "auto",
  "periods": {
    "2026-12": {
      "delivery": "C:/.../2026 DECEMBER/TNLD DELIVERY NUMBER DECEMBER 2026.xlsx",
      "transit": "C:/.../TNLD Transit 01-31,12, 2026.xls",
      "sync_copies": ["C:/.../ວຽກ/2 transit 2026/TNLD Transit file December 2026.xls", "C:/.../OPENBOT/..."],
      "summary_sheet_prefix": "SUMMERY",
      "pttlao_sheet_prefix": "SUMMERY PTTLAO"
    },
    "2027-01": {
      "delivery": "C:/.../2027 JANUARY/TNLD DELIVERY NUMBER JANUARY 2027.xlsx",
      "transit": "C:/.../TNLD Transit 01-31,01, 2027.xls",
      "sync_copies": ["C:/.../ວຽກ/2 transit 2027/...", "C:/.../OPENBOT/..."],
      "summary_sheet_prefix": "SUMMERY",
      "pttlao_sheet_prefix": "SUMMERY PTTLAO"
    }
  }
}
```
- ຊື່ sheet `SUMMERY 01-31.12.2026` ໃນເດືອນໃໝ່ຈະກາຍເປັນ `SUMMERY 01-31.01.2027` (ຫຼືຊື່ຕາມແມ່ແບບບໍລິສັດ) ⇒ Worker ຄົ້ນຫາດ້ວຍ prefix `SUMMERY` ແລະ ກວດວ່າມີແບບດຽວ, ບໍ່ fix ຊື່ເດືອນໃນໂຄ້ດ.

### 9.2 ຂັ້ນຕອນຂະຫຍາຍເດືອນໃໝ່ (Month Rollover)
| ຂັ້ນ | ເມື່ອໃດ | ເຮັດຫຍັງ | ຜົນທີ່ຕ້ອງໄດ້ |
|---|---|---|---|
| R1 ກະກຽມແມ່ແບບ | ກ່ອນສິ້ນເດືອນ 1–2 ມື້ | ຢືນຢັນ/ກຽມແມ່ແບບເດືອນໃໝ່ Delivery + Transit (ສຳເລັດຈາກເດືອນເກົ່າທີ່ລຶບຂໍ້ມູນ daily ແລ້ວ ຫຼື ແມ່ແບບຂອງບໍລິສັດ) | ໄຟແມ່ແບບທີ່ມີສູດ/ຮູບແບບ/merge ຄົບ, ບໍ່ມີຂໍ້ມູນເດືອນເກົ່າຄ້າງ |
| R2 ສ້າງງວດໃໝ່ | ກ່ອນວັນທີ 1 | ລັນ `python tnld_auto.py new-month --period 2027-01 --template <path>`: ສ້າງໂຟນເດີ/ສຳເນົາໄຟ, ສ້າງ `SUMMERY` period ໃໝ່, ກວດໂຄງສ້າງ, ບັນທຶກ config, ສ້າງ sync copies ໃໝ່, ສຳຮອງເດືອນເກົ່າ | `config.json` ມີ period ໃໝ່, baseline ledger ໃໝ່, ກວດຜ່ານ |
| R3 ກວດໂຄງສ້າງ | ກ່ອນເລີ່ມ | ກວດ sheet SUMMERY ທົ່ວໄປ + PTTLAO (ຖ້າໃຊ້), ແຖວຫັວຕາຕະລາງ/ແຖວ template, ສູດ Operation ຄໍລຳ V, ຮູບແບບ Transit, Calculation Automatic | ບໍ່ມີບັນຫາ schema; ຖ້າບໍ່ຜ່ານ ⇒ ບໍ່ເປີດເດືອນໃໝ່ |
| R4 ວັນທີ 1 ເລີ່ມໃຊ້ | ວັນທີ 1 ຂອງເດືອນ | n8n ເລືອກ period ຈາກ S ຂອງແຖວ; Worker ຂຽນໃສ່ໄຟເດືອນໃໝ່. ຖ້າໄຟເດືອນໃໝ່ຍັງບໍ່ມີ ⇒ **ຢຸດ + alert**, ຫ້າມ append ຕໍ່ໄຟເດືອນເກົ່າ | ຂໍ້ມູນວັນທີ 1 ໄປໄຟໃໝ່ຖືກຕ້ອງ, ເດືອນເກົ່າບໍ່ຖືກແຕະ |
| R5 ປິດເດືອນເກົ່າ | ຫຼັງ cutoff ວັນສຸດທ້າຍ | ລັນ verify ສຸດທ້າຍ, ສະຫຼຸບຍອດ/flag ຄ້າງ, archive ເດືອນເກົ່າ (read-only + sha256), ບໍ່ລຶບ | ມີລາຍງານປິດເດືອນ ແລະ ສຳເນົາ archive |

### 9.3 ປີໃໝ່ (Year Rollover)
- ປີໃໝ່ເປັນພຽງ `period` ໃໝ່ໃນ config: ໂຟນເດີ `1 TNLD DELIVERY 2027`, `2 transit 2027`, ຊື່ໄຟ/ສຳເນົາ sync ໃໝ່ ທັງໝົດມາຈາກ config; ບໍ່ຂຽນ path ປີຕາຍໂຕໃນໂຄ້ດ.
- ຖ້າເດືອນທັນວາ 2026 ມີແຖວທີ່ S ເປັນວັນທີ 01.01.2027 ⇒ ແຖວນັ້ນໄປເດືອນ 01/2027 ໂດຍອັດຕະໂນມັດ (split ຕາມ S), ບໍ່ປົນກັບເດືອນ 12/2026.
- ຖ້າແມ່ແບບປີໃໝ່ມີການປ່ຽນໂຄງສ້າງ (ເຊັ່ນ ເພີ່ມ/ລົດຄໍລຳ, ປ່ຽນຊື່ sheet) ⇒ ຕ້ອງອັບເດດ parser/config ແລະ ຜ່ານ test ກ່ອນ; ລະບົບຈະບໍ່ເດົາໂຄງສ້າງເອງ.

### 9.4 Power Query ແລະ n8n ຕອນປ່ຽນເດືອນ/ປີ
- **Power Query**: ໃຊ້ parameter `Period` / `Year` ຫຼື ອ່ານຈາກຕາຕະລາງ config ໃນ Excel; query ບໍ່ຕ້ອງແກ້ທຸກເດືອນ. `register.csv` ສະສົມທຸກ period ໃນ SQLite ດຽວ ⇒ ລາຍງານສາມາດເປັບທຽບເດືອນ/ປີໄດ້.
- **n8n**: ເພີ່ມ workflow ປະຈຳເດືອນ (ວັນສຸດທ້າຍ 18:00 ຫຼື ວັນທີ 1 ເຊົ້າ 08:00) ເພື່ອເອີ້ນ `new-month --check` / `close-month --check`, ກວດວ່າໄຟເດືອນໃໝ່ພ້ອມ; ຖ້າບໍ່ພ້ອມ ⇒ alert ກ່ອນວັນທີ 1. Workflow ປະຈຳວັນອ່ານ period ຈາກ config/auto.
- **Archive**: ທຸກເດືອນ/ປີ ສຳຮອງໄຟ + ledger snapshot ໄປ `backups/archive/YYYY-MM/` ແລະ ບໍ່ລຶບເດືອນເກົ່າ.

### 9.5 ການທົດສອບ Rollover
- ຈຳລອງຂ້າມປີ 31.12.2026 → 01.01.2027 ເທິງສຳເນົາ: ແຖວ S 31.12 ໄປ period 2026-12, ແຖວ S 01.01 ໄປ period 2027-01; ໄຟປີ 2026 ບໍ່ຖືກແຕະ.
- ຖ້າໄຟເດືອນໃໝ່ຍັງບໍ່ທັນມີ ⇒ ລະບົບຕ້ອງ block + ແຈ້ງເຕືອນຊັດເຈນ, ບໍ່ append ລົງໄຟເດືອນເກົ່າ.
- ຖ້າແມ່ແບບເດືອນໃໝ່ຂາດສູດ/ຫົວຕາຕະລາງ ⇒ `new-month` ປະຕິເສດ ແລະ ບອກຈຸດທີ່ຂາດ.

---

## 10. ແຜນງານ, ຂົງເຂດວຽກ ແລະ ກຳນົດເວລາ

> ກຳນົດເວລາເປັນ “ມື້ເຮືອດວຽກ” ຕໍ່ຈາກວັນອະນຸມັດແຜນ; ສາມາດດັດໄດ້ຕາມຄວາມພ້ອມຂອງເຈົ້າຂອງ.

| ໄລຍະ | ກິດຈະກຳຫຼັກ | ໄລຍະ | ຜົນສົ່ງມອບ | ເກນຜ່ານ |
|---|---|---|---|---|
| **P0 ກຽມຄວາມພ້ອມ** | ກວດເຄື່ອງ (Excel 2021, Python, Node 26), ຕິດຕັ້ງ n8n local, ສ້າງໂຟນເດີ/ສິດ, ກຳນົດ cutoff 17:40, ຊ່ອງທາງແຈ້ງເຕືອນ | 1 ມື້ | n8n ລັນ localhost ໄດ້, config ເບື້ອງຕົ້ນ | n8n ເປີດ-ປິດໄດ້, ບໍ່ມີ error |
| **P1 ມາດຕະຖານຂໍ້ມູນ + baseline + rollover** | ຢືນຢັນໂຄງສ້າງ daily sheet, ສ້າງ SQLite schema, baseline sheet ທີ່ມີຢູ່ (ບໍ່ auto ປະມວນຜົນຊ້ຳ), ກົດ flag, ອອກແບບ config ແລະ flow ເດືອນ/ປີໃໝ່ (ຂໍ້ 9) | 1 ມື້ | schema + baseline ledger + config rollover + ເອກະສານກົດ | ກວດ 45 daily sheets ເກົ່າ ບໍ່ຖືກປະມວນຜົນຊ້ຳ; config ຮອງຮັບ 2027-01 |
| **P2 Python Worker ຂຽນ Excel** | ແຍກ module: parser ຍືດຫຍຸ່ນ, delivery append, operation fill+recalc, transit append+format+merge, backup/sync, verify; `new-month/close-month`; unit tests + ທົດສອບ rollover ຂ້າມເດືອນ/ປີ | 4 ມື້ | Worker CLI (`precheck/run/verify/new-month`) + tests | replay ຂໍ້ມູນ 4 sheets 21–23.12 (19 ແຖວ) ເທິງໄຟສຳຮອງ ໄດ້ຜົນກົງກັບໄຟທີ່ກວດແລ້ວ 100%, ແຖວເກົ່າບໍ່ປ່ຽນ; rollover 31.12→01.01 ຜ່ານ |
| **P3 Power Query ກວດ + ລາຍງານ** | ສ້າງ `TNLD_Auto_Report.xlsx`: qDailyPreview, qRegister, qChecks, qDailySummary, qReconcile; Refresh on Open; ທົດສອບກັບຂໍ້ມູນ 21–23.12 | 2 ມື້ | ໄຟລາຍງານ + query | Refresh ຜ່ານ, ພົບ anomaly ຕົວຢ່າງ (71,713; invoice 9 ຫຼັກ; ຊ້ຳ) ໄດ້ |
| **P4 n8n Workflow** | Schedule + manual webhook, Execute Command, IF/flag, Notify, Error Workflow, retry, lock/saved check; ຕັ້ງ service ເລີ່ມ boot | 2 ມື້ | `tnld-daily-workflow.json` + ລັນໄດ້ | ທົດສອບ trigger ສຳເລັດ/flag/ໄຟ locked ໄດ້ຄົບ |
| **P5 UAT + Shadow run** | ທົດສອບກັບໄຟ copy ຄື P2; ຈາກນັ້ນລັນຄູ່ກັບວຽກມື/AI 3 ມື້ (n8n ບໍ່ຂຽນໄຟຈິງ ຫຼື ຂຽນແບບ dry-run ກ່ອນ), ທຽບຜົນ | 3 ມື້ | ລາຍງານ UAT + 3 ມື້ shadow | 3/3 ມື້ ຜົນກົງກັນ, ບໍ່ມີແຖວຊ້ຳ, ບໍ່ເສຍ token |
| **P6 Go-live + ສົ່ງມອບ** | ປິດ routine AI 17:40; ເປີດ n8n ຂຽນໄຟຈິງ; ສົ່ງ SOP, ຝຶກເຈົ້າຂອງ 10 ນາທີ, ກຳນົດຜູ້ເບິ່ງແຍງ | 1 ມື້ | SOP + ລະບົບ live | ມື້ທຳອິດລັນອັດຕະໂນມັດສຳເລັດ, ເຈົ້າຂອງພຽງໃສ່ຂໍ້ມູນ |

**ລວມ: 14 ມື້ເຮືອດວຽກ (ປະມານ 3 ອາທິດ).** ຖ້າຕ້ອງການເລີ່ມໃຊ້ໄວ: ຫຼັງ P2 ສາມາດລັນ Worker ດ້ວຍມືໄດ້ກ່ອນ (ແບບບໍ່ເສຍ token) ແລ້ວຄ່ອຍເພີ່ມ Power Query ແລະ n8n ໃນ P3–P4.

### 10.1 ແຜນການທາງເລືອກ (Quick Win 5 ມື້)
ຖ້າເຈົ້າຕ້ອງການຫຼຸດ token ດ່ວນ: ເຮັດ P0+P1+P2 ກ່ອນ (5 ມື້) ⇒ ໄດ້ Worker ລັນດ້ວຍມື/Windows Task Scheduler ແບບບໍ່ເສຍ token; ຫຼັງຈາກນັ້ນຄ່ອຍເພີ່ມ Power Query ແລະ n8n ໃຫ້ເປັນລະບົບເຕັມ.

---

## 11. ແຜນທົດສອບ ແລະ ເກນຍອມຮັບ (Acceptance Criteria)

| # | ກໍລະນີທົດສອບ | ວິທີທົດສອບ | ເກນຜ່ານ |
|---|---|---|---|
| T1 | Replay ຂໍ້ມູນຈິງ 21–23.12.2026 | ແລ່ນ Worker ເທິງໄຟສຳຮອງກ່ອນແກ້ (backup 11:47/11:51) ໃນ sandbox | Delivery 19 ແຖວ (r146–164), Operation 19 ແຖວ (r149–167), Transit 19 ແຖວ (r148–166) ຄ່າ/ສີ/merge/ຂອບ ກົງກັບໄຟທີ່ກວດແລ້ວ; old rows 7–147 ບໍ່ປ່ຽນ; PTT-LAO ບໍ່ປ່ຽນ |
| T2 | Idempotency (ລັນຊ້ຳ) | ລັນ Worker ຄັ້ງທີ 2 ໃສ່ໄຟດຽວກັນ | ບໍ່ເພີ່ມແຖວ, ບໍ່ແກ້ໄຟ, ລາຍງານ `0 new rows` |
| T3 | ຄ່າຜິດປົກກະຕິ | ໃສ່/ໃຊ້ແຖວທີ່ມີ Lrt30=71,713 ຫຼື invoice 9 ຫຼັກ/ຊ້ຳ | ລະບົບ flag, ບໍ່ແກ້ ແລະ ບໍ່ເດົາ; ແຈ້ງເຕືອນຖືກຕ້ອງ |
| T4 | ໄຟເປີດຄ້າງ/ບໍ່ saved | ຈຳລອງ/ເປີດໄຟຄ້າງແກ້ | ບໍ່ຂຽນທັບ; ແຈ້ງເຕືອນ; ບໍ່ເສຍຂໍ້ມູນ |
| T5 | Rollback | ຈຳລອງ verify ລົ້ມ ຫຼື COM error ກາງທາງ | ຄືນໄຟຈາກ backup ໄດ້ ແລະ ledger ບໍ່ຂຽນສຳເລັດຜິດ |
| T6 | Power Query refresh | ເປີດ `TNLD_Auto_Report.xlsx` ຫຼື Refresh All | ຂໍ້ມູນ 21–23.12 ຄົບ, ກວດພົບ flag ຕົວຢ່າງ, ໄວພໍສົມຄວນ (<30 ວິນາທີ) |
| T7 | n8n trigger | ທົດສອບ Schedule 17:40 ແລະ manual webhook | ເຮັດວຽກຄົບ, ສົ່ງແຈ້ງເຕືອນ, retry/error workflow ເຮັດວຽກ |
| T8 | Shadow run 3 ມື້ | ລັນຄູ່ກັບວຽກເກົ່າ 3 ມື້ | ຜົນກົງກັນ 3/3, ບໍ່ມີແຖວຊ້ຳ, token AI = 0 ຕອນລັນ |
| T9 | ຄວາມປອດໄພ/ຂໍ້ມູນ | ກວດ log, ສິດ, network | n8n ຟັງ localhost, ບໍ່ມີ secret ໃນ log/CSV, ບໍ່ແຕະ production/Cloudflare/D1 |
| T10 | Rollover ເດືອນ/ປີ | ຈຳລອງ 31.12.2026 → 01.01.2027 ເທິງໄຟ copy | ແຖວຕາມ S ໄປ period ຖືກຕ້ອງ; ເດືອນ/ປີເກົ່າບໍ່ຖືກແຕະ; ບໍ່ມີໄຟໃໝ່ ⇒ block + alert, ບໍ່ append ຕໍ່ເກົ່າ |
| T11 | ແມ່ແບບເດືອນໃໝ່ບໍ່ຄົບ | ລອງ `new-month` ກັບແມ່ແບບທີ່ຂາດສູດ/ຫົວຕາຕະລາງ | ປະຕິເສດ ແລະ ບອກຈຸດທີ່ຂາດ; ບໍ່ສ້າງ config ທີ່ໃຊ້ວຽກບໍ່ໄດ້ |

---

## 12. ຄ່າໃຊ້ຈ່າຍ ແລະ ການບໍ່ເສຍ Token

| ລາຍການ | ຄ່າໃຊ້ຈ່າຍ | ໝາຍເຫດ |
|---|---|---|
| n8n ແບບ self-hosted ເທິງ PC | 0 | Community Edition, ບໍ່ໃຊ້ n8n Cloud; ຕ້ອງເປີດ PC ຕອນ 17:40 ຫຼື catch-up ຕອນ boot |
| Power Query | 0 | ມີໃນ Excel 2021 ທີ່ມີຢູ່ແລ້ວ |
| Python + pywin32 + SQLite | 0 | open source, ລັນ local |
| Excel COM / Worker | 0 | ບໍ່ເອີ້ນ API ພາຍນອກ |
| ແຈ້ງເຕືອນ | 0 (ເລີ່ມຕົ້ນໃຊ້ log/desktop/Telegram bot ຟຣີ) | ຖ້າໃຊ້ SMS/WhatsApp Business API ອາດມີຄ່າບໍລິການ |
| AI/LLM token ຕອນລັນ | **0** | ລະບົບ deterministic; ປິດ routine OpenBot 17:40 ຫຼັງ cutover |
| ຄ່າບຳລຸງຮັກສາ | ເວລາພາຍໃນ | ກວດ log/backup ອາທິດລະ 1 ຄັ້ງ, ອັບເດດ n8n ເມື່ອຈຳເປັນ |

> ການປະຢັດ token: ປັດຈຸບັນວຽກປະຈຳວັນຕ້ອງໃຫ້ AI ອ່ານ/ຂຽນ Excel ທຸກມື້. ຫຼັງລະບົບ live, AI ຈະບໍ່ຖືກເອີ້ນໃນວຽກປະຈຳວັນເລີຍ ⇒ token ຫຼຸດເຫຼືອ 0 ສຳລັບຂະບວນການນີ້; ຈະໃຊ້ token ສະເພາະເມື່ອເຈົ້າຂໍໃຫ້ປັບປຸງ/ສອບຖາມນອກລະບົບເທົ່ານັ້ນ.

---

## 13. ຄວາມສ່ຽງ ແລະ ມາດຕະການຫຼຸດຜ່ອນ

| ຄວາມສ່ຽງ | ຜົນກະທົບ | ມາດຕະການ |
|---|---|---|
| ເຈົ້າຂອງກຳລັງແກ້ Excel ຢູ່ຂະນະລະບົບລັນ | ຂໍ້ມູນຂັດ/ຂຽນທັບບໍ່ໄດ້ | ກວດ Saved/lock ກ່ອນ; ບໍ່ບັນທຶກແທນເອງ; ແຈ້ງເຕືອນໃຫ້ Save ແລ້ວ trigger ຄືນ; ບໍ່ແຕະໄຟທີ່ open ຜິດ |
| ໄຟລະບົບ/Excel crash ກາງທາງ | ໄຟເສຍ ຫຼື ຂໍ້ມູນເຄິ່ງ | backup ກ່ອນແກ້, ຂຽນແບບ atomic (save ແລ້ວ verify), rollback ອັດຕະໂນມັດ, log |
| ຂໍ້ມູນຕົ້ນສະບັບຜິດ (Lrt30 71,713 ແລະອື່ນໆ) | ຄິດໄລ່ຜິດ ຖ້າຂຽນຜ່ານ | ກົດ flag/ຢຸດ ບໍ່ເດົາ; ບັນທຶກ source ແລະ ລໍເຈົ້າຂອງຢືນຢັນ; ບໍ່ auto-correct |
| ໂຄງສ້າງ daily sheet ປ່ຽນ (ເຊັ່ນ ມີຄໍລຳ tank) | ອ່ານຜິດຄໍລຳ | parser ອ່ານຫົວຕາຕະລາງແບບຍືດຫຍຸ່ນ, validate schema, ຢຸດຖ້າບໍ່ຮູ້ຈັກ |
| PC ປິດຢູ່ເວລາ 17:40 | ວຽກບໍ່ລັນຕາມເວລາ | catch-up ຕອນ boot; log “missed schedule”; manual webhook; ຖ້າຕ້ອງການ 24/7 ຄ່ອຍໃຊ້ PC/VPS ແຍກ (ບໍ່ໃນແຜນນີ້) |
| n8n ອັບເດດແລ້ວພັງ | ວຽກຫຼຸດ | pin version, ສຳຮອງ workflow/data, ທົດສອບກ່ອນອັບເດດ, ມີ manual CLI ເປັນ fallback |
| Power Query refresh ໄມ່ທັນ/ຊ້າ | ລາຍງານລ່າຊ້າ | ຈຳກັດ daily sheets ທີ່ອ່ານ, ອ່ານ register.csv ເປັນຫຼັກ, ກຳນົດ Refresh on Open ແລະ ທົດສອບເວລາ <30 ວິນາທີ |
| ຂໍ້ມູນລັດ/ຄວາມປອດໄພ | ຂໍ້ມູນລູກຄ້າຫຼຸດ | n8n localhost + auth, ບໍ່ເກັບ secret ໃນ CSV/log, ບໍ່ແຕະ production, ສຳຮອງໄຟໃນເຄື່ອງ |

---

## 14. ສິ່ງທີ່ບໍ່ຢູ່ໃນຂອບເຂດ (Out of Scope)
- ບໍ່ປ່ຽນໂຄງສ້າງ/ຮູບແບບ/ຟອນ/ການພິມຂອງເອກະສານເດີມ ຫຼື ປ່ຽນສູດ Operation ເກົ່າ.
- ບໍ່ຍ້າຍຂໍ້ມູນຂຶ້ນ cloud, ບໍ່ແຕະ Cloudflare/D1, production, ຂໍ້ມູນລູກຄ້າ ຫຼື ການເງິນ.
- ບໍ່ໃຫ້ລະບົບແກ້ຕົວເລກ/ພິມຜິດເອງ ໂດຍບໍ່ມີການຢືນຢັນ (ຍົກເວັ້ນກົດ normalization ທີ່ຮູ້ຈັກ ເຊັ່ນ ຕັດ space, ຮູບແບບວັນທີ, `Thailoil` → `Thai Oil` ຕາມ mapping ເກົ່າ).
- ບໍ່ປ່ຽນ workflow ຂອງທີມ/Sigma demo ຫຼື repo GitHub; ວຽກນີ້ເປັນ local Excel automation ເທົ່ານັ້ນ.
- ບໍ່ຮັບປະກັນການຮັບຂໍ້ມູນຈາກແຫຼ່ງອື່ນ (email/ERP) ໃນໄລຍະນີ້; ສາມາດເພີ່ມໄດ້ພາຍຫຼັງ.

---

## 15. ຂໍ້ຕົກລົງເບື້ອງຕົ້ນທີ່ຕັ້ງໄວ້ (ປ່ຽນໄດ້ງ່າຍ)
1. **ເວລາລັນ:** 17:40 ທຸກມື້ (ຮັກສາເວລາເດີມ) + catch-up ຕອນເປີດເຄື່ອງ + ປຸ່ມສັ່ງດ້ວຍມື.
2. **ຂໍ້ມູນເຂົ້າ:** ໃຊ້ daily sheet ໃນ `TNLD DELIVERY NUMBER DECEMBER 2026.xlsx` ຕາມເດີມ, ຫົວຕາຕະລາງແຖວ 5, ຂໍ້ມູນແຖວ 6 ລົງໄປ. ບໍ່ຕ້ອງຍ້າຍໄປແອັບອື່ນ.
3. **ນະໂຍບາຍ flag:** ຄ່າຜິດປົກກະຕິ ⇒ ຢຸດ batch ແລະ ແຈ້ງເຕືອນ; ບໍ່ຂຽນຜ່ານໂດຍບໍ່ມີການຢືນຢັນ.
4. **n8n:** self-hosted local ເທິງ PC ນີ້ (ຟຣີ, ບໍ່ໃຊ້ Docker/Cloud), ແຈ້ງເຕືອນເບື້ອງຕົ້ນເປັນ log + ໜ້າຈໍ/Telegram (ຖ້າຕ້ອງການ).
5. **Power Query:** ເປັນຊັ້ນກວດ/ລາຍງານໃນ `TNLD_Auto_Report.xlsx` ບໍ່ແກ້ໄຟຫຼັກ.
6. **AI token:** ບໍ່ໃຊ້ AI ໃນ runtime; ປິດ routine AI ຫຼັງຈາກ shadow run ຜ່ານ 3 ມື້.
7. **ເດືອນ/ປີໃໝ່:** ລະບົບບໍ່ hardcode 2026; `config.json` ກຳນົດ period ແລະ path ຕໍ່ເດືອນ/ປີ; ແຖວຂ້າມເດືອນ/ປີ ຈັດຕາມວັນທີ S; ຕ້ອງມີແມ່ແບບເດືອນໃໝ່ກ່ອນວັນທີ 1 ຫຼື ລະບົບຈະ block ແລະ ແຈ້ງເຕືອນ; ເດືອນເກົ່າ archive ບໍ່ລຶບ.

---

## 16. ຂັ້ນຕອນຕໍ່ໄປທີ່ຈະເລີ່ມໄດ້ທັນທີ
1. ອະນຸມັດແຜນ (ຫຼືເລືອກ Quick Win 5 ມື້).
2. ສ້າງໂຄງເກືອງໂຟນເດີ + baseline ledger ຈາກສະຖານະທີ່ກວດແລ້ວວັນທີ 23.12.2026.
3. ເລີ່ມ P2: ຂຽນ Worker ແລະ replay ຂໍ້ມູນ 21–23.12 ເທິງໄຟສຳຮອງ ເພື່ອພິສູດວ່າໄດ້ຜົນກົງກັບວຽກທີ່ເຮັດດ້ວຍມື.
4. ຕິດຕັ້ງ n8n local ແລະ ສ້າງ workflow ຕາມຂໍ້ 8, ທົດສອບ trigger/flag/rollback.
5. ສ້າງ Power Query report ແລະ ທົດສອບ Refresh.
6. ກະກຽມແມ່ແບບເດືອນ/ປີຖັດໄປ ແລະ ທົດສອບ `new-month` ຂ້າມປີ 31.12.2026 → 01.01.2027.
7. Shadow run 3 ມື້ ⇒ ປິດ routine AI ⇒ live.

---

*ເອກະສານນີ້ເປັນແຜນງານ ບໍ່ໄດ້ແກ້ໄຂໄຟ Excel ຫຼືລະບົບຈິງໃນຂະນະທີ່ລໍການອະນຸມັດ.*
