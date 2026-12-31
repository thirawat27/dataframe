# dataframe

แพ็กเกจของ [QBNex](https://github.com/thirawat27/QBNex) สำหรับตารางที่คอลัมน์มีชื่อ (ตัวเลขหรือข้อความ)
แบบ DataFrame ของ pandas อ่านเขียนไฟล์ CSV, JSON และ Excel กรอง เรียง จัดกลุ่ม รวมตาราง ทำตาราง pivot
จัดการวันที่และค่าที่หายไป คำนวณค่าแบบเลื่อนหน้าต่างและสถิติ และสร้างกราฟเป็น SVG หรือ PNG

[English](README.md)

```text
qbit install dataframe
```

แพ็กเกจ [siamtext](https://github.com/thirawat27/siamtext) จะติดตั้งมาให้ด้วย ใช้กับวันที่ภาษาไทย

อัปเดตด้วย `qbit update dataframe` ถ้าอยู่ในโปรเจกต์ (โฟลเดอร์ที่มี `qbnex.toml` ซึ่ง `qbit init` สร้างให้)
คำสั่ง `qbit install dataframe` จะบันทึกรุ่นไว้ใน `qbnex.lock` ด้วย ทุกเครื่องจึงใช้รุ่นเดียวกัน
แพ็กเกจอื่นอยู่ที่ [qbit registry](https://github.com/thirawat27/qbit-registry)

```basic
'$IMPORT:'dataframe'
df = DF_ReadCSV("people.csv")
DF_Print DF_Sort(df, "age desc")
DF_Print DF_GroupBy(df, "city", "salary:mean")
```

## Showcase

ทั้งหมดนี้มาจาก [examples/report.bas](examples/report.bas) ซึ่งพิมพ์ตาราง ชื่อชีตของไฟล์ Excel ที่สร้าง และชีตที่อ่านกลับมา
แล้วทำหน้า PDF ด้วย [pagecraft](https://github.com/thirawat27/pagecraft) (`qbit install dataframe pagecraft`):

```text
  month  north  south  east
0   Jan    120     80    45
1   Feb    135     95    52
2   Mar    150     90    61
3   Apr    142    110    70
4   May    168    125    66
5   Jun    181    140    79
Sales
Totals
  region  units_sum
0   East        373
1  North        931
2  South        640
```

<table align="center">
  <tr>
    <td width="50%" align="center"><img src="docs/images/sales_line.svg" width="100%" alt="กราฟเส้น เป็น SVG"><br>กราฟเส้น เป็น SVG</td>
    <td width="50%" align="center"><img src="docs/images/sales_bar.png" width="100%" alt="กราฟแท่ง เป็น PNG"><br>กราฟแท่ง เป็น PNG</td>
  </tr>
  <tr>
    <td width="50%" align="center"><img src="docs/images/sales_stacked.svg" width="100%" alt="กราฟแท่งซ้อน เป็น SVG"><br>กราฟแท่งซ้อน เป็น SVG</td>
    <td width="50%" align="center"><img src="docs/images/sales_pie.png" width="100%" alt="กราฟวงกลม เป็น PNG"><br>กราฟวงกลม เป็น PNG</td>
  </tr>
  <tr>
    <td width="50%" align="center"><img src="docs/images/heights.svg" width="100%" alt="ฮิสโทแกรมจาก array เป็น SVG"><br>ฮิสโทแกรมจาก array เป็น SVG</td>
  </tr>
</table>

[examples/explore.bas](examples/explore.bas) สำรวจรายการสั่งซื้อหนึ่งปี:

<table align="center">
  <tr>
    <td width="50%" align="center"><img src="docs/images/months.svg" width="100%" alt="ยอดรายเดือนกับค่าเฉลี่ยเคลื่อนที่"><br>ยอดรายเดือนกับค่าเฉลี่ยเคลื่อนที่</td>
    <td width="50%" align="center"><img src="docs/images/quarters.svg" width="100%" alt="ตาราง pivot เป็นแผนที่ความร้อน"><br>ตาราง pivot เป็นแผนที่ความร้อน</td>
  </tr>
  <tr>
    <td width="50%" align="center"><img src="docs/images/spread.svg" width="100%" alt="การกระจายของแต่ละเมือง"><br>การกระจายของแต่ละเมือง</td>
    <td width="50%" align="center"><img src="docs/images/trend.svg" width="100%" alt="จุดกับเส้นแนวโน้ม"><br>จุดกับเส้นแนวโน้ม</td>
  </tr>
</table>

## ทำอะไรได้บ้าง

แพ็กเกจมีสามโมดูล `dataframe` มีตาราง ไฟล์ CSV และ Excel การจัดกลุ่ม การรวมตาราง และกราฟ
อีกสองโมดูลนำ `dataframe` เข้ามาให้เองแล้วเพิ่มความสามารถ โปรแกรมจึงมีเฉพาะส่วนที่ใช้:

| `$IMPORT` | เพิ่ม |
| --- | --- |
| `dataframe_analysis` | วันที่ การคำนวณแบบเลื่อนหน้าต่าง อันดับ การแบ่งช่วง ตาราง pivot และการเปลี่ยนรูปตาราง |
| `dataframe_files` | JSON, HTML, Markdown, SQL, ความกว้างคงที่, `DF_Load` กับ `DF_Save` และการอ่าน CSV ทีละส่วน |

```basic
'$IMPORT:'dataframe_analysis'
'$IMPORT:'dataframe_files'

' อ่าน จัดระเบียบ เพิ่มคอลัมน์
j = DF_ReadJSON("orders.json", "data.items")
j = DF_ToDate(j, "day", "dd/mm/bbbb")             ' 31/12/2568 -> 2025-12-31
j = DF_Compute(j, "size", "if(price * qty >= 1000, 'large', 'small')")
j = DF_Compute(j, "written", "datetext(day, 'd mmmm bbbb', 'th')")

' รายเดือนพร้อมค่าเฉลี่ยเคลื่อนที่ ตารางเมืองกับขนาด และการรวมตาราง
m = DF_Resample(j, "day", "month", "price:mean, qty:sum as pieces")
m = DF_Rolling(m, "mean3", "pieces", 3)
DF_Print DF_Pivot(j, "town", "size", "qty:sum", -1)
DF_Print DF_Merge(j, towns, "town = name", "left")

' ส่งออก
PRINT DF_ToMarkdown$(m)
DF_Save m, "months.json"
DF_SaveXLSX j, "orders.xlsx", "Orders", "", "day:date, price:money", "freeze, filter"
```

ไฟล์ที่ใหญ่เกินหน่วยความจำอ่านทีละส่วนได้ (`DF_OpenCSV`, `DF_ReadPart`) คอลัมน์ที่ระบุชื่อ
ในอาร์กิวเมนต์สุดท้ายของ `DF_ReadCSV` จะเป็นข้อความตามที่เขียนไว้ (`007`, `NA`) ส่วน `DF_AddRow` กับ `DF_DropRow`
ใช้เพิ่มและลบทีละแถว ข้อมูลใน array เข้าออกด้วย
`DF_AddNumbers`, `DF_AddTexts`, `DF_GetNumbers` และ `DF_GetTexts` ฟังก์ชัน `DF_ToHTML$`, `DF_ToMarkdown$`,
`DF_ToJSON$`, `DF_ChartSVG$` และ `DF_ChartPNG$` คืนเป็นข้อความ นำไปใช้ในหน้าเว็บหรือบอตได้ทันที

**ทุกฟังก์ชันอยู่ใน [docs/reference.md](docs/reference.md)** (ภาษาอังกฤษ) พร้อมบอกว่าอยู่ในโมดูลไหน รวมถึงอันดับ ควอนไทล์ การแบ่งช่วง สหสัมพันธ์
การเปลี่ยนแปลงระหว่างแถว วิธีเติมค่าที่หายไป และฟังก์ชันในนิพจน์

## กราฟ

มีกราฟเส้น พื้นที่ แท่ง (วางข้างกัน ซ้อนกัน หรือแนวนอน) จุด (มีเส้นแนวโน้มได้) วงกลม ฮิสโทแกรม กล่อง
และแผนที่ความร้อน บันทึกเป็น SVG หรือ PNG พร้อมชื่อกราฟ
ชื่อแกน คำอธิบายสี สเกลเลขกลม สี และขนาด คำสั่งเดียววาดคอลัมน์ของตารางได้เลย
ถ้าต้องการปรับละเอียดให้ใช้ handle ของกราฟ และใช้กับ array ได้ด้วย:

```basic
DF_Plot df, "line", "month", "north, south", "sales.svg", "Sales by month"

c = DF_Chart("stacked", "ยอดขาย")               ' line area bar hbar stacked scatter pie hist box heatmap
DF_ChartFrame c, df, "month", "north, south"   ' คอลัมน์แกน x (กลุ่มหรือตัวเลข) และคอลัมน์แกน y
DF_ChartLabels c, "Month", "Units"
DF_ChartColors c, "#1b9e77, #d95f02"           ' หรือ red, navy, ... ที่เหลือใช้ชุดสีในตัว
DF_ChartSize c, 800, 450                        ' ปกติ 640 x 400
DF_ChartSave c, "sales.png"                     ' .svg หรือ .png
DF_ChartFree c

DIM v(1 TO 200) AS DOUBLE                       ' array: DF_ChartSeries, DF_ChartXY
h = DF_Chart("hist", "Heights"): DF_ChartSeries h, "cm", v(): DF_ChartBins h, 12
```

`DF_ChartCategories c, names$` ตั้งชื่อแท่งหรือชิ้น (บรรทัดละชื่อ แบบที่ `DF_Unique$` ให้มา)
`DF_ChartLegend c, 0` ซ่อนคำอธิบายสี (ปกติแสดงเมื่อมีหลายชุดข้อมูลหรือเป็นกราฟวงกลม)
`DF_ChartTrend c, 1` วาดเส้นตรงที่เข้ากับจุดมากที่สุด `DF_ChartSVG$(c)` คืนข้อความ SVG
และ `DF_ChartPNG$(c)` คืนไบต์ของไฟล์ PNG สีเขียนเป็น `#rgb`, `#rrggbb` หรือชื่อสีพื้นฐาน (black white red green blue
yellow orange purple gray brown pink cyan magenta navy teal) นอกเหนือจากนี้เป็น error
ค่าอนันต์และเลขที่เกิน 1E+300 ถูกข้ามไปเหมือนค่าที่หายไป ข้อความใน SVG เป็น `<text>` จริงแบบ UTF-8
จึงแสดงภาษาไทยและภาษาอื่นได้ ส่วน PNG (RGB, deflate) โมดูลวาดเองด้วยฟอนต์ 8 x 16 ในตัว
ซึ่งมีเฉพาะตัวอักษรของ code page 437 ตัวอื่นจะกลายเป็น `?`

## ไฟล์ Excel

```basic
DF_SaveXLSX df, "people.xlsx", "People"         ' ชีตเดียว
DF_AddSheet df, "People"                        ' หลายชีตในไฟล์เดียว
DF_AddSheet totals, "Totals", "24, 12"          ' ความกว้างคอลัมน์เป็นจำนวนตัวอักษร ("" คือพอดีข้อความ)
DF_AddSheet days, "Days", "", "day:date, price:money", "freeze, filter"  ' รูปแบบเซลล์ และหัวตารางที่ค้างไว้
DF_SaveSheets "report.xlsx"
PRINT DF_XLSXSheets$("report.xlsx")             ' ชื่อชีต บรรทัดละชื่อ
t = DF_ReadXLSX("report.xlsx", "Totals")        ' ชีตตามชื่อ หรือชีตแรก
```

แถวหัวตารางเป็นตัวหนา ตัวเลขเป็นตัวเลขจริง และข้อความ (UTF-8) เก็บใน shared strings
ตอนอ่านรับทั้ง shared string, inline string, ตัวเลข, TRUE/FALSE (เป็นข้อความ) เซลล์ว่าง และเซลล์ error (ค่าที่หายไป)
คอลัมน์ที่เป็นตัวเลขจะเป็นคอลัมน์ตัวเลขเหมือน `DF_ReadCSV` เซลล์ข้อความยังเป็นข้อความเสมอไม่ว่าหน้าตาเป็นอย่างไร
(`0812345678`, `007`, `None`) มีเฉพาะคอลัมน์ที่เซลล์อื่นเป็นตัวเลขเท่านั้นที่ N/A, NaN, null และคำทำนองนี้หมายถึงค่าที่หายไป
วันที่ยังเป็นตัวเลข (จำนวนวันนับจากปี 1900 ตามที่ Excel เก็บ) แปลงเป็นวันที่ได้ด้วย `DF_ToDate(df, "day", "excel")` ของ `dataframe_analysis` ส่วน `DF_SaveXLSX` ไม่ยุ่งกับชีตที่เพิ่มด้วย `DF_AddSheet`
ส่วน `DF_SaveSheets` เริ่มสมุดงานใหม่ทุกครั้ง แม้เขียนไฟล์ไม่สำเร็จ ไฟล์เดิมถูกแทนที่เมื่อไฟล์ใหม่สมบูรณ์แล้วเท่านั้น
กราฟและไฟล์ Excel สร้างด้วยโมดูล BASIC ล้วน (ไฟล์ Excel ใช้โมดูลมาตรฐาน `zip`)

[examples/report.bas](examples/report.bas) สร้างกราฟห้าแบบ สมุดงานหนึ่งไฟล์ และ PDF ตัวอย่างอื่น:

| | |
|---|---|
| [clean](examples/clean.bas) | จัดระเบียบคำตอบแบบสำรวจ ทั้งตัวพิมพ์ ค่าที่หายไป แถวซ้ำ และหลายคำในเซลล์เดียว |
| [orders](examples/orders.bas) | รวมตารางลูกค้า สินค้า และรายการสั่งซื้อ เขียนใบเรียกเก็บเป็น SQL และรวมยอด 50,000 แถวทีละส่วน |
| [prices](examples/prices.bas) | ราคาหุ้น: ค่าเฉลี่ยเคลื่อนที่ ช่วงที่ตกหนักสุด เดือนที่ดีที่สุด กราฟสองรูป และไฟล์ Excel |

## แบบคลาส

โมดูล `dataframe_class` มีคลาส `DataFrame` ซึ่งมีคำสั่งของอีกสามโมดูลโดยไม่ต้องขึ้นต้นด้วย `DF_` ไม่ต้องถือหมายเลขเฟรม
และเขียนต่อกันเป็นสายได้:

```basic
'$IMPORT:'dataframe_class'
DIM people AS NEW DataFrame("people.csv"), pay AS DataFrame
pay = people.Filter("age >= 18").GroupBy("dept", "salary:mean as pay").Sort("pay", -1)
pay.Print
PRINT pay.Rows; pay.GetText(0, "dept")
pay.Save "pay.xlsx"
```

ตัวแปรของคลาสเป็นการอ้างอิง `b = a` จึงหมายถึงเฟรมเดียวกัน ถ้าต้องการอีกเฟรมให้ใช้ `a.Copy`
หน่วยความจำของเฟรมไม่ได้คืนเอง โปรแกรมที่ทำงานนาน เช่น เซิร์ฟเวอร์หรือลูปยาว ให้ทำเครื่องหมายไว้ก่อนเริ่มงานแล้วคืนเมื่อเสร็จ
ทุกเฟรมที่สร้างระหว่างนั้นจะถูกคืน รวมถึงเฟรมกลางสาย ถ้าจะเก็บเฟรมใดไว้ให้ใช้ `df.Keep` ถ้าจะคืนเฟรมเดียวให้ใช้ `df.Free`:

```basic
mark = DataFrame.Mark
total = total + DataFrame.ReadCSV(f$).Filter("ok = 1").Stat("sales", "sum")
DataFrame.Release mark
```

`df.Raw` คือหมายเลขเฟรมที่อยู่ข้างใน ใช้กับคำสั่งที่คลาสไม่มี (กราฟ และสมุดงานหลายแผ่น) ส่วน `DataFrame.Of(handle)`
สร้างวัตถุจากหมายเลขเฟรม คลาสต้องใช้ QBNex ที่ใหม่กว่า 3.1.0 ส่วนโมดูลอื่นใช้กับรุ่นเดิมได้ตามปกติ

## เรื่องที่ควรรู้

ตารางอยู่ในหน่วยความจำทั้งหมด ตัวเลขใช้ 8 ไบต์ ข้อความใช้ 4 ไบต์ และข้อความที่ไม่ซ้ำกันเก็บไว้อย่างละชุด
`DF_ReadCSV` ถือทั้งไฟล์ไว้ระหว่างอ่าน ไฟล์ที่ใหญ่กว่านั้นใช้ `DF_OpenCSV` อ่านทีละส่วน

คอลัมน์ตัวเลขเก็บค่าเป็น DOUBLE คอลัมน์ CSV ที่มีเลขจำนวนเต็มซึ่ง DOUBLE เก็บให้ตรงไม่ได้
(เช่นรหัส `1234567890123456789`) จึงเป็นคอลัมน์ข้อความ ถ้าต้องการตัวเลขให้ใช้ `DF_AsType df, "id", "number"`
ซึ่งจะปัดเศษ เลขศูนย์นำหน้าในคอลัมน์ตัวเลขของ CSV จะหายไป ไฟล์ CSV ต้องเป็น UTF-8
รหัสตัวอักษรอื่นเป็น error ไม่ใช่ตารางที่ตัวอักษรเพี้ยน

ในนิพจน์ `round` ปัดครึ่งออกจากศูนย์ (2.5 ได้ 3 ส่วน pandas ได้ 2) `min` และ `max` ข้ามค่าที่หายไป
(`max(5, missing)` ได้ 5) การคำนวณอื่นที่มีค่าที่หายไปจะได้ค่าที่หายไป

ตัวเลขเข้าออกเป็นข้อความ (`DF_Values$`, `DF_FromValues`): บรรทัดแรกคือขนาด แล้วตามด้วยบรรทัดละแถว
โมดูล `dfai` ของแพ็กเกจ [mlkit](https://github.com/thirawat27/mlkit) แปลงตารางเป็น tensor และแปลงกลับ

ใช้ใน web build (`qb web`) ไม่ได้ เพราะโมดูล `zip`, `hash` และ `utf8` ที่แพ็กเกจใช้เป็นแบบ native

แพ็กเกจเขียนด้วย BASIC ล้วน โปรแกรมที่ใช้โมดูลนี้จึงไม่ต้องมีไลบรารีวางไว้ข้าง ๆ
(รุ่นก่อน 0.3.0 มีไลบรารี Rust ชื่อ `qb_dataframe` ฟังก์ชันเหมือนเดิม)
คำอธิบายของทุกฟังก์ชันอยู่ใน [docs/reference.md](docs/reference.md)

## โครงสร้าง

| ที่อยู่ | คืออะไร |
| --- | --- |
| `bas/` | โมดูลทั้งหมด |
| `docs/reference.md` | ทุกฟังก์ชัน (ภาษาอังกฤษ) |
| `docs/images/` | กราฟในหน้านี้ ซึ่งตัวอย่างสร้างขึ้น |
| `examples/` | โปรแกรมที่ใช้แพ็กเกจ |
| `tests/frame/` | ข้อมูลทดสอบและผลลัพธ์ของ pandas (`gen_expected.py` สร้างและรวมไว้ใน `tests/cases/pandas.in` ส่วน `gen_features.py` สร้าง `features.in`) |
| `tests/cases/` | โปรแกรมพร้อมผลที่ต้องได้ ซึ่ง CI รันด้วย QBNex |

## การทดสอบ

ถ้าจะลองสิ่งที่แก้กับ QBNex ให้ติดตั้งโฟลเดอร์นี้และแพ็กเกจที่ชุดทดสอบกับตัวอย่างใช้:
`qbit install .` และ `qbit install qbtest pagecraft` แล้วรันโปรแกรมทดสอบด้วยตัวรัน conformance
ในสำเนาของ [QBNex](https://github.com/thirawat27/QBNex) ที่อยู่ข้างกัน:

```text
cargo run --release -p qbnex-conformance -- --qb <qb> --cases ../dataframe/tests/cases
```

แท็ก `v<version>` ที่ตรงกับ `package.toml` เป็นตัวปล่อยรุ่น: [release workflow](.github/workflows/release.yml)
แนบ zip ไฟล์เดียวที่ใช้ได้ทุกระบบ แล้วบอตของ [registry](https://github.com/thirawat27/qbit-registry) จะขึ้นรายการให้เอง

## สัญญาอนุญาต

[MIT](LICENSE): ใช้ แก้ไข และขายสิ่งที่ทำจากมันได้ ขอแค่เก็บประกาศลิขสิทธิ์และข้อความใบอนุญาตไว้กับสำเนาของ dataframe
