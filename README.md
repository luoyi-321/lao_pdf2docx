# lao_pdf2docx — แปลง PDF ภาษาลาวเป็น Word (.docx) พร้อมกู้คืนสระ/วรรณยุกต์

## ติดตั้ง
```bash
pip install -r requirements.txt
# ไม่บังคับ: LibreOffice (สำหรับ --preview), tesseract + lao.traineddata (สำหรับ --ocr)
```

## ใช้งาน
| คำสั่ง | ทำอะไร |
|---|---|
| `python lao_pdf2docx.py file.pdf --inspect` | วินิจฉัย: ตัวอักษร, glyph เสีย, รูป, ฟอนต์, หน้าสแกน |
| `python lao_pdf2docx.py file.pdf -o out.docx` | แปลงเป็น Word |
| `python lao_pdf2docx.py *.pdf -o outdir/` | แปลงหลายไฟล์ |
| `--font "Phetsarath OT"` | ฟอนต์ลาวใน Word (ค่าเริ่มต้น Phetsarath OT) |
| `--ref-font Phetsarath_OT.ttf` | ฟอนต์อ้างอิงสำหรับจับคู่รูปร่าง glyph (แนะนำ: ใช้ฟอนต์เดียวกับที่ใช้สร้าง PDF) |
| `--map map.json` | ตาราง mapping เอง เช่น `{"F70A":"ໍ"}` หรือ `{"Saysettha:123":"ິ"}` (ฟอนต์ legacy) |
| `--glyph-mode auto/always/bad-only` | auto = เชื่อ glyph จากฟอนต์สำหรับฟอนต์ลาว (แนะนำ) |
| `--keep-lines` | เก็บการขึ้นบรรทัดตามต้นฉบับ (ไม่รวมย่อหน้า) |
| `--flow` | จัดหน้าแบบง่าย (ขอบ 2 ซม.) แทนการจัดหน้าให้เหมือน PDF |
| `--no-tables` | ไม่ตรวจจับตาราง |
| `--ocr` | OCR หน้าสแกนด้วย tesseract `-l lao` (ถ้าไม่มี จะใส่เป็นรูปภาพแทน) |
| `--preview` | render หน้าแรกของ .docx เป็น PNG เพื่อตรวจ |
| `--report r.json` | บันทึกรายงานผลต่อหน้า |

## ลำดับการกู้คืน glyph → Unicode
1. cmap ของฟอนต์ที่ฝังใน PDF
2. ชื่อ glyph (`uni0EC9`, `uni0EC9.small`, `niggahita_maiTholao` …)
3. จับคู่รูปร่าง outline กับฟอนต์ลาวอ้างอิง (ฟอนต์ในระบบ + `--ref-font`) — ใช้กับ subset font ที่ไม่มีชื่อ glyph
4. ตาราง `--map` ของผู้ใช้

จากนั้น normalize ภาษาลาว: `ໍ+າ → ຳ`, สลับวรรณยุกต์ไปไว้หลังสระบน/ล่าง, ลบเครื่องหมายซ้ำ และลบ glyph ที่พิมพ์ซ้อน (fake bold)

## คอลัมน์ในรายงาน
| คอลัมน์ | ความหมาย |
|---|---|
| bad_in | glyph ที่ ToUnicode เสีย (PUA / U+FFFD) |
| recovered | glyph ที่แก้จากฟอนต์ |
| bad_left | glyph ที่กู้ไม่ได้ (ควรเป็น 0) |
| invalid_seq | สระ/วรรณยุกต์ที่ไม่มีพยัญชนะนำ (ควรเป็น 0) |

## จัดหน้าให้เหมือน PDF (ค่าเริ่มต้น)
- ขอบกระดาษตามตำแหน่งข้อความใน PDF, แต่ละหน้า PDF = หนึ่งหน้า Word
- ข้อความที่ซ้ำด้านบน/ล่างทุกหน้า → header/footer ของ Word, เลขหน้า → ฟิลด์ PAGE อัตโนมัติ
- ระยะห่างบรรทัด, ระยะก่อนย่อหน้า, การเยื้อง, ตัวหนา (รวมตัวหนาจำลองของ Word), ข้อความซ้าย-ขวาบรรทัดเดียวกัน (tab)
- ความกว้างคอลัมน์และความสูงแถวของตาราง, ตำแหน่งรูป
- ผลจะตรงที่สุดเมื่อเครื่องที่เปิดไฟล์ Word มีฟอนต์เดียวกับ PDF (เช่น Phetsarath OT)
- ยังไม่รองรับ: หลายคอลัมน์, กล่องข้อความลอย

## Web interface (หน้าเว็บ)
```bash
pip install -r requirements.txt -r requirements-web.txt
python webapp.py          # เปิด http://127.0.0.1:8765 ในเบราว์เซอร์อัตโนมัติ
```
ลากไฟล์ PDF ใส่หน้าเว็บ → กด **Convert to Word** → ดาวน์โหลด .docx (หลายไฟล์ได้เป็น .zip)
ทุกอย่างทำงานในเครื่อง ไฟล์ไม่ถูกส่งออกไปภายนอก มีฟอนต์อ้างอิง Noto Sans Lao (OFL) ในโฟลเดอร์ `fonts/` ใช้อัตโนมัติ

## Windows installer
ต้อง build บน Windows (PyInstaller สร้าง .exe ข้ามระบบจาก macOS ไม่ได้):
1. ติดตั้ง Python 3.12 จาก python.org (ติ๊ก *Add python.exe to PATH*) และ Inno Setup 6 จาก jrsoftware.org
2. ดับเบิลคลิก `build_windows.bat`
3. ได้ `dist\LaoPDF2Word-Setup-1.0.0.exe` (ตัวติดตั้ง, ไม่ต้องใช้สิทธิ์ admin) และ `dist\LaoPDF2Word\` (แบบพกพา)

หรือ push ขึ้น GitHub แล้วรัน workflow **Build Windows installer** (`.github/workflows/build-windows.yml`) → ดาวน์โหลด installer จาก Artifacts

ผู้ใช้: เปิด **Lao PDF to Word** จาก Start menu → หน้าต่างดำจะแสดงที่อยู่เว็บและเปิดเบราว์เซอร์ให้ → ปิดหน้าต่างดำเพื่อออกจากโปรแกรม
แนะนำให้เครื่องผู้ใช้ติดตั้งฟอนต์ Phetsarath OT เพื่อให้ไฟล์ Word แสดงผลถูกต้อง
