# ZMME004 — Update Batch Characteristic

ใช้ T-code `ZMME004` ใน SAP GUI เพื่อบันทึกหรือแก้ **Characteristic ของ Batch ที่มีอยู่แล้ว** เช่น เลขใบรับรอง เลข Heat และค่าผลตรวจ QC โดยแก้ได้หลาย Batch ในครั้งเดียว คลิกเลข **Batch** ใน ALV ผลบันทึกเพื่อเปิด `MSC3N` แล้วดูค่าที่แท็บ **Classification**

## เลือกโหมดให้ตรงกับงาน

| โหมด | ใช้เมื่อ | เมื่อกด Execute (F8) |
|---|---|---|
| **Direct Screen Entry** | ต้องใส่ค่าเหมือนกันให้ Batch หนึ่งรายการหรือหลายรายการใน Material และ Plant เดียวกัน | บันทึกทันที แล้วแสดงผล |
| **Excel Upload** | แต่ละ Batch มีค่าต่างกัน หรือต้องอัปโหลดข้อมูลหลาย Material หรือ Plant | เปิด **Preview** ให้ตรวจค่า แล้วบันทึกเมื่อกด **Update** |

### Direct Screen Entry

1. เลือก **Direct Screen Entry** แล้วกรอก **Material** และ **Plant**
2. กรอก **Batch** ช่องซ้าย หากแก้ Batch เดียวให้เว้นช่อง **To** หากแก้เป็นช่วงให้กรอกทั้งสองช่อง หรือใช้ปุ่ม **Multiple Selection** ด้านขวาเพื่อเลือกหลายรายการหรือหลายช่วง
3. เลือก **Characteristic** ด้วย F4 แล้วกรอก **Value** ใส่ได้สูงสุด 5 คู่และต้องกรอกอย่างน้อยหนึ่งคู่ เว้นทั้งสองช่องสำหรับคู่ที่ไม่ใช้
4. ตรวจ Material, Plant, Batch และ Value แล้วกด **Execute (F8)** โปรแกรมจะใช้ค่าชุดเดียวกันกับทุก Batch ที่พบในรายการที่เลือก จากนั้นแสดงผลราย Batch

ปุ่ม **×** ข้าง Characteristic ใช้ล้างช่องกรอกของคู่นั้น ถ้าต้องการล้างค่าที่บันทึกอยู่ใน SAP ให้เลือก Characteristic และกรอก `BLANK` ในช่อง Value

### Excel Upload

1. เลือก **Excel Upload** แล้วกด **Download Template** เพื่อบันทึกไฟล์ `ZMME004_Template.xlsx` ที่มีแท็บ **Template** เพียงแท็บเดียว แถว 1 แสดงกลุ่มคอลัมน์ และแถว 2 มี `**header` ที่ A2
2. เริ่มกรอกข้อมูลที่แถว 3 วาง **Material**, **Plant**, **Batch** ในคอลัมน์ B, C, D ตั้งแต่คอลัมน์ E ใช้ชื่อเทคนิคของ Characteristic ตาม Batch Class ที่เกี่ยวข้อง
3. ใช้ F4 ที่ **File name** เพื่อเลือกไฟล์ที่กรอกแล้ว จากนั้นกด **Execute (F8)**
4. ตรวจ **Preview** โดยดูคอลัมน์ **Current** (ค่าใน SAP) คู่กับ **Excel** (ค่าที่ขอแก้) และดูคอลัมน์ **Message** แถวสีเหลืองที่ขึ้น `Ready for update` พร้อมให้บันทึก แถวสีแดงแสดงสาเหตุที่ยังอัปเดตไม่ได้
5. กด **Update** เพื่อบันทึก **ทุกแถวที่ขึ้น `Ready for update`** รวมถึงแถวที่ Filter ซ่อนอยู่ ถ้าต้องการแก้ไฟล์ก่อน ให้กด **Back** ออกจาก Preview แล้วเลือกไฟล์ใหม่
6. ใน ALV ผลการบันทึก ไฟเขียวคือ Batch ที่บันทึกสำเร็จ ไฟแดงให้ดู **Message** แล้วแก้เฉพาะรายการที่ผิด โปรแกรมบันทึกแยกทีละ Batch

| ค่าที่กรอกใน Excel | ผลที่ต้องการ |
|---|---|
| เซลล์ว่าง | เก็บค่าที่มีอยู่ |
| `BLANK` | ล้างค่าของ Characteristic นั้น |
| `0` | อัปเดตเป็นศูนย์ หาก Characteristic รับค่านี้ |
| ค่าอื่น เช่น `CERT-001` | ส่งค่าไปอัปเดตตามชนิดและกติกาของ Characteristic |

ทั้งสองโหมดบันทึกค่า **โรงงานผลิต** (`Z_BATCH_Z10_FACTORY` ถึง `Z_BATCH_Z80_FACTORY` ตาม Class ที่กำหนด) ที่ฟิลด์ **Vendor Batch** (`MCH1-LICHA`) ซึ่ง Classification ใช้อ้างอิง ใส่ `BLANK` เพื่อล้างค่า และเว้นช่องว่างเพื่อคงค่าเดิม

ตัวอย่างสมมติสำหรับตาราง **Data Test** แบบหัวคอลัมน์ที่ A1 ซึ่งยังอัปโหลดได้ ให้เปลี่ยนชื่อ Characteristic และรหัสในแต่ละแถวเป็นค่าของระบบจริง

| MATNR | PLANT | BATCH | Z_EXAMPLE_CERT | Z_EXAMPLE_RESULT |
|---|---|---|---|---|
| MAT001 | 1000 | BATCH001 | CERT-001 | 0 |
| MAT001 | 1000 | BATCH002 | BLANK | |

แถวแรกขอเปลี่ยนเลขใบรับรองและบันทึกผลเป็นศูนย์ แถวที่สองขอล้างเลขใบรับรองและคงค่าผลตรวจเดิม หากรหัส Batch มีเลขศูนย์นำหน้าที่ต้องรักษา ให้ตั้งคอลัมน์ Batch เป็น **Text** ก่อนกรอกใน Excel

### เมื่อพบข้อความผิดพลาด

| อาการ | สิ่งที่ตรวจ |
|---|---|
| เปิดไฟล์ไม่ได้ หรือไม่มีข้อมูล | ตรวจนามสกุล `.xlsx` และดูว่า worksheet แรกมีหัวคอลัมน์และข้อมูลตั้งแต่แถว 2 |
| `No value to update` | ตรวจว่ามีค่าที่จะเปลี่ยนอย่างน้อยหนึ่งช่อง ถ้าตั้งใจล้างค่าให้ใช้ `BLANK` |
| Characteristic ไม่อยู่ใน Class | ตรวจชื่อเทคนิคและ Batch Class ของ Material นั้น |
| อ่าน Batch Classification ไม่ได้ | ตรวจ Material, Batch และ Class Assignment ใน `MSC3N` |
| โปรแกรมหยุดที่ข้อความสิทธิ์ Plant | ตรวจรหัส Plant ในรายการ และสิทธิ์ของผู้ใช้ใน Plant นั้น |
| Preview พร้อม แต่ Update ขึ้นไฟแดง | อ่านข้อความจาก SAP ในคอลัมน์ **Message** เช่น ค่าที่ Class ไม่อนุญาตหรือรายการถูกล็อก |

## รายละเอียดสำหรับทีม SAP

> ขอบเขต: ยุบ ZMMI002 (GJS) กับโปรแกรมที่มันเรียก คือ ZMME03_PLEDGE (เฉพาะ path pledge)
> และ FM `ZCA_UPDATE_BATCH_CHAR` / `ZCA_GET_OBJ_CLASS` ให้เหลือโปรแกรมเดียว ไม่พึ่ง FG ZCA01
> หน้าจอเปลี่ยนตาม design ใหม่ (Direct Screen Entry / Excel Upload) ดูรายละเอียดที่
> [สิ่งที่ตั้งใจเปลี่ยน](#สิ่งที่ตั้งใจเปลี่ยนจาก-zmmi002--zmme03_pledge)

RICEFW: แถว 21 (ZMME004) ใน `THE_RICEFW_List_V2.0_PP_ABAP_Estimate_20261103.xlsx`

### ลำดับการประมวลผล

```mermaid
flowchart TD
  A["Selection screen"] --> B{"Input Method"}
  B -->|"Direct Screen Entry"| C["อ่าน batch จาก MCHA\nmaterial + plant + batch range"]
  B -->|"Excel Upload"| D["อ่าน sheet แรกของไฟล์ .xlsx"]
  C --> E["เช็คสิทธิ์ M_MATE_WRK ทุก plant"]
  D --> P["เช็คสิทธิ์ M_MATE_WRK ทุก plant"]
  E -->|"ผ่าน"| F["วนทีละ batch"]
  E -->|"ไม่ผ่าน"| X["M3 855 แล้วหยุด"]
  P -->|"ไม่ผ่าน"| X
  P -->|"ผ่าน"| V["อ่านค่าเดิมและแสดง Preview"]
  V -->|"กด Update"| F
  V -->|"กด Back"| Q["กลับหน้ากรอกข้อมูล"]
  F --> G["หา batch class ของ material\nINOB / KSSK / KLAH"]
  G --> H["BAPI_OBJCL_GETDETAIL\nค่าปัจจุบัน"]
  H --> I["ใส่ค่าใหม่ตามชนิด char\nCHAR / NUM / DATE / CURR"]
  I --> J["BAPI_OBJCL_CHANGE\nCOMMIT หรือ ROLLBACK"]
  J --> K["SALV: ผลการบันทึกราย Batch"]
```

กติกาหลัก: อัปเดตเฉพาะ characteristic ที่มีค่า ช่องว่างไม่แตะค่าเดิม ถ้าต้องการล้างค่าให้ใส่คำว่า `BLANK`
(ตัวพิมพ์ใดก็ได้) ใส่หลายค่าในช่องเดียวได้โดยคั่นด้วย `;` เช่น `A;B` characteristic ที่ไม่อยู่ใน batch class ของ material ทำให้ batch นั้น error ทั้งแถว
ไม่มีการอัปเดตบางส่วน ค่าแบบ single value จะทับของเดิม ส่วน multiple value จะเพิ่มต่อจากค่าที่มีอยู่
แต่ละ batch commit แยกกัน แถวที่ error จะไม่กระทบแถวอื่น

## Selection screen

| Object | ชนิด | Text | หมายเหตุ |
|---|---|---|---|
| `R_SCR` / `R_XLS` | Radio | Direct Screen Entry / Excel Upload | สลับ block ที่แสดง |
| `P_MATNR` | Parameter | Material | โหมดจอ |
| `P_WERKS` | Parameter | Plant | โหมดจอ |
| `S_CHARG` | Select-option | Batch | ว่าง To = batch เดียว, ใส่หลายช่วงได้ |
| `P_ATN1`–`P_ATN5` | Parameter + F4 + ปุ่มล้าง | Characteristic | F4 กรองตาม batch class ของ material บนจอ |
| `P_VAL1`–`P_VAL5` | Parameter (lower case) | Value | |
| `P_FILE` | Parameter + F4 | File name | อ่านเฉพาะ sheet แรกของไฟล์ |
| `ZTPL` | Pushbutton | Download Template | บันทึกไฟล์ .xlsx แท็บเดียวแบบ `**header` พร้อมหัวคอลัมน์ตัวอย่าง Z10 |

Download Template ใช้ ABAP2XLSX (`ZCL_EXCEL` และ `ZCL_EXCEL_WRITER_2007`) ซึ่งต้อง Active ในระบบ SAP ที่ติดตั้งโปรแกรม

Text symbols: `B01` Input Method, `B02` Option Update, `B03` File Path, `C01` Characteristic,
`M01` Direct Screen Entry, `M02` Excel Upload, `T01` Download Template, `N01`/`N02` ข้อความช่วยกรอก Direct Entry, `B04`/`B05` ชื่อหน้าจอ Preview และปุ่ม Update

### Excel layout

| A | B | C | D … |
|---|---|---|---|
| Material | Plant | Batch | ชื่อ characteristic เช่น `ZMM_LOCATION_CODE`, `ZSO_BOI_NO`, `ZQM_UDCODE` |

- แบบ **Template** ใช้ `**header` ที่ A2, Key ที่ B2:D2, Characteristic ตั้งแต่ E2 และข้อมูลตั้งแต่แถว 3
- แบบ **Data Test** ใช้หัวคอลัมน์แถว 1, Key ที่ A1:C1, Characteristic ตั้งแต่ D1 และข้อมูลตั้งแต่แถว 2
- คอลัมน์ Characteristic ที่หัวว่างและแถวที่ Key ทั้งสามช่องว่างจะถูกข้าม
- Material ผ่าน `MATN1` ส่วน Plant กับ Batch ผ่าน `ALPHA` (cell ตัวเลข `996211` จะกลายเป็น `0000996211`)
- หลายค่าในช่องเดียวคั่นด้วย `;` (แยกเป็นค่าละแถวแล้ว condense ทีละค่า)
- characteristic ชนิด DATE รับได้ทั้ง `YYYYMMDD`, `DD.MM.YYYY` และ cell วันที่ของ Excel (serial)

## โครงไฟล์

| ไฟล์ | หน้าที่ |
|---|---|
| `zmme004.prog.abap` | REPORT + event ทั้งหมด เรียก method อย่างเดียว |
| `zmme004_top.prog.abap` | TYPES กลาง (`ty_char_value`, `ty_batch_row`, `ty_result`) |
| `zmme004_s01.prog.abap` | Selection screen |
| `zmme004_d01.prog.abap` | Class definition |
| `zmme004_p01.prog.abap` | Class implementation |

แยกเป็น 4 class ตามหน้าที่: `lcl_workbook` (upload แล้วอ่าน sheet แรกของ .xlsx),
`lcl_batch_char` (อ่านและอัปเดต classification แทน FG ZCA01), `lcl_screen` (event ของ selection screen)
และ `lcl_app` (flow หลัก + ALV) ส่วน `lcx_error` เป็น exception ที่มีข้อความสำหรับแสดงผู้ใช้

### ตาราง FORM → METHOD

| เดิม | Method | ทำอะไร |
|---|---|---|
| ZMMI002 `f4_get_filename` | `lcl_screen=>f4_file` | เลือกไฟล์ |
| `upload_file` | `lcl_app->read_excel`, `lcl_workbook=>read_first_sheet` | อ่าน sheet แรกเป็นแถว |
| `built_table_upload` | `lcl_app->build_output_table` | สร้างตาราง dynamic สำหรับ ALV |
| `convert_exit` | `lcl_app=>to_matnr`, `alpha_in` | แปลง key |
| `update_batch_char` | `lcl_app->update_batches` | วนทีละ batch |
| FM `ZCA_UPDATE_BATCH_CHAR` | `lcl_batch_char->update`, `apply_value`, `set_char_value` | GETDETAIL → ใส่ค่า → CHANGE |
| `split_mult_val` (LZCA01F01) | `lcl_batch_char->split_values` | แยกค่าที่คั่นด้วย `;` |
| `delete_batch_char` (LZCA01F01) | `lcl_batch_char->apply_value` (ค่า `BLANK`) | ล้างค่า characteristic |
| FM `ZCA_GET_OBJ_CLASS` | `lcl_batch_char->batch_class` | หา batch class ของ material |
| `show_output_pld`, `set_fcat_output`, `show_alv_output` | `lcl_app->show_result`, `set_column_texts` | SALV |
| AUTHORITY-CHECK `M_MATE_WRK` ใน `upload_file` | `lcl_app->check_plant_authority` | เช็คสิทธิ์ plant |

ไม่ได้ยกมา: path unpledge ทั้งหมด (`search_mat_batch_by_char`, screen 100, `update_status`, `undo_update`,
`check_lock`, …) เพราะ ZMMI002 ส่ง `r_pledge = 'X'` ตายตัว, `show_f4_help` (ไม่มีใครเรียก),
`check_coil_pledged` / `check_coil_balance` / เช็ควันที่ pledge (ทำงานเฉพาะ `sy-tcode = 'ZMME03_1'`)

## สิ่งที่ตั้งใจเปลี่ยนจาก ZMMI002 / ZMME03_PLEDGE

1. โปรแกรมเดียว ไม่มี `SUBMIT` และไม่เรียก FG ZCA01 / TYPE-POOL ZERP
2. เพิ่มโหมด Direct Screen Entry (ไม่มีในของเดิม) ตาม design ใหม่
3. อ่าน Excel ด้วย `cl_gui_frontend_services=>gui_upload` + `cl_fdt_xl_spreadsheet` แทน
   `KCD_EXCEL_OLE_TO_INT_CONVERT` ซึ่งใช้ OLE และใช้ไม่ได้บน SAP GUI for HTML ผลคือรับเฉพาะ `.xlsx`
   และอ่านเฉพาะ sheet แรก (design แรกมี listbox เลือก worksheet แต่ functional ให้ตัดออก 01.12.2026)
4. ตัดหน้าตัวอย่าง Excel template บน selection screen ของ ZMMI002 (text `T00`–`V06`) ตาม design ใหม่
5. ตัดเช็คสิทธิ์ `ZMME03_SD` / `ZMME03_MM` / `ZMME03_QM` (เช็คตาม prefix ชื่อ characteristic)
   เพราะเป็น object ของ GJS และไม่มีบนระบบ THE ไม่มีเช็คสิทธิ์ราย characteristic group (WH / QC / PRD,
   `ZTMM_CHAR_GROUP`) ด้วย functional (Nichchar R.) ยืนยันให้ตัดออกเมื่อ 01.12.2026
6. หา batch class ไม่ตัด clint `765` / `766` และ class `ZMM_INFO%` แบบของเดิม เพราะเป็นค่าเฉพาะระบบ GJS
7. ค่า `BLANK` ล้างในการเรียก `BAPI_OBJCL_CHANGE` ครั้งเดียวกัน แทน `CACL_OBJECT_VALIDATION_MAINT` +
   `CLAP_DDB_SAVE_CLASSIFICATION` รอบสอง และไม่ต้อง `WAIT UP TO 10 SECONDS` ผลต่าง: ของเดิมลบเฉพาะค่าแรก
   ของ characteristic แบบ multiple value ส่วนตัวใหม่ลบทุกค่าของ characteristic นั้น
8. ตัด logic ที่ IMPORT จาก memory ID `ZFG_MAT_SPEC` / `ZUD_MAT_SPEC` / `ZNEWMAT_IND` (ใช้เฉพาะตอนถูกเรียกจาก ZQMI003)
9. characteristic ที่ไม่อยู่ใน class → error ทั้งแถวพร้อมข้อความ (ของเดิมปล่อยให้ BAPI ตอบ)
10. แถวที่ไม่มีค่าให้อัปเดตขึ้นข้อความ `No value to update` (ของเดิมไฟแดงแต่ข้อความว่าง)

### Quirk ที่คงไว้ตามต้นฉบับ

- เช็คสิทธิ์ plant ด้วย `M_MATE_WRK` `ACTVT = 03` (display) ทั้งที่โปรแกรมแก้ข้อมูล ถ้า plant ใดไม่ผ่านจะหยุดทั้งไฟล์
- Excel ตรวจว่าค่า Classification ปัจจุบันอ่านได้ใน Preview ผ่าน `BAPI_OBJCL_GETDETAIL` แล้วอ่านซ้ำตอนกด Update ก่อนรวมค่าจาก Excel
- object key ใช้ `MCH1` (batch ระดับ material/client) = material 40 ตัว + batch
- Description ของ characteristic (F4 และหัวคอลัมน์ ALV) อ่านจาก `CABNT` ภาษา `E` เสมอ
  บนระบบนี้มี text แค่ภาษา `E` (บางตัวเก็บข้อความไทยไว้ใต้ `E`)

## Config — ZTCA001

ไม่มี ค่าที่เป็น constant ใน code: class type `023`, object table `MCH1` / `MARA`, auth object `M_MATE_WRK`
ทั้งหมดเป็นค่ามาตรฐานของ SAP

## สิ่งที่ต้องทำฝั่ง SAP

- [x] รัน `_ref/yzmme004_testdata.abap` (`YZMME004_TESTDATA` ใน `$TMP`) ผล 25.11.2026 client 110:
      `TCUCH-KZDCH = 1` (batch ระดับ material → `MCH1` ถูก), batch class `ZBATCH_Z10`…`ZBATCH_Z90`
      ผูกกับ material ผ่าน INOB(MARA)/KSSK ได้, characteristic มีเฉพาะใน `ZBATCH_Z10` (24 ตัว
      CHAR/NUM single value), ไม่มี FM `ZCA_*` และ auth object `ZMME03_*` บนระบบ, ยังไม่มี batch ใน MCHA
- [ ] Pull ผ่าน abapGit แล้ว syntax check ZMME004 (abaplint ผ่านแล้ว แต่ไม่ได้ตรวจ signature ของ
      `cl_fdt_xl_spreadsheet`, `cl_salv_*`, `cl_gui_frontend_services` เพราะไม่มี stub)
- [ ] เช็ค text symbols / selection texts ใน SE38 (ส่งมากับ XML แล้ว)
- [ ] กด Download Template ใน Excel Upload โดยยังไม่ได้เลือกไฟล์ แล้วตรวจแท็บ Template แท็บเดียว, `**header` ที่ A2 และลอง Upload ข้อมูลที่กรอกในแถว 3
- [ ] Upload ไฟล์ Data Test เดิมที่เริ่มหัวคอลัมน์ A1 แล้วตรวจว่า Preview อ่าน Batch และ Characteristic ถูกคอลัมน์
- [ ] ทดสอบ Excel บน SAP GUI for HTML: เลือกไฟล์ → Execute → Preview → Back แล้วตรวจว่าไม่มีค่าเปลี่ยนใน `MSC3N`
- [ ] ทดสอบ Excel Preview ที่มีทั้งแถวพร้อมบันทึกและแถวผิดพลาด แล้วกด Update ตรวจผลใน ALV และ `MSC3N`
- [ ] ทดสอบเซลล์ว่าง, `BLANK`, `0` ทั้งกรณีตั้งค่าใหม่และแทนค่าเดิม รวมถึง DATE / NUM และ multiple value
- [ ] ทดสอบ Direct Screen Entry ว่า Execute บันทึกและแสดง ALV ตามเดิม
- [ ] ทดสอบ Factory Characteristic ใน Direct Screen Entry และ Excel Upload โดยตรวจทั้ง `MCH1-LICHA` และ Classification ครอบคลุมการเปลี่ยนค่า, `BLANK`, เซลล์ว่าง และแถวที่แก้ Factory พร้อม Characteristic อื่น
- [x] สิทธิ์ตามกลุ่ม characteristic: ไม่ทำ (ดูข้อ 5)
- [ ] คุยกับ functional เรื่อง material type Z10/Z20/Z50 ว่าต้องจำกัดไหม
