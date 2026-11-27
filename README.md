# Docx Macro Repair

## Đây là 1 sản phẩm của AI, nên sẽ không tránh khỏi sai sót. 

Công cụ Windows sửa và chuyển file Word về `.docx` sạch — dùng cho thư mục văn bản bị nhiễm
macro (docm đổi đuôi thành docx, hoặc tải về từ email) khiến Word báo
*"The file cannot be opened because there are problems with the contents"*.

Phần lớn file gặp lỗi này không hỏng nội dung: chúng chỉ bị **đổi đuôi từ `.docm` sang `.docx`**
mà phần thực thi (VBA, ribbon callback, payload nhúng) vẫn còn nằm trong file. Word thấy
`[Content_Types].xml` khai báo main part là `macroEnabled` nhưng đuôi file lại là `.docx` → từ chối mở.

Tool dựng lại đúng package đó thành `.docx` thật và bỏ phần thực thi, **giữ nguyên toàn bộ nội dung**.

## Tải về

Vào trang **[Releases](../../releases/latest)** và tải `Docx-Macro-Repair.exe` — chạy trực tiếp,
không cần cài Python.

Link cố định, luôn trỏ bản mới nhất (dùng để gửi cho người khác):

```
https://github.com/<owner>/<repo>/releases/latest/download/Docx-Macro-Repair.exe
```

## Nó xử lý những gì

| Gặp | Kết quả |
|---|---|
| `.docx` bị đổi đuôi từ `.docm` mà chưa gỡ sạch | dựng lại thành `.docx` sạch, **ghi đè tại chỗ, giữ nguyên tên file** |
| `.docm` (macro-enabled thật) | dựng lại thành `.docx`, xoá file `.docm` gốc |
| `.doc` mà thực chất là package OOXML (docm/docx đổi đuôi) | dựng lại thành `.docx`, xoá file `.doc` gốc |
| `.doc` nhị phân (OLE/CFB) | convert qua Word COM với `AutomationSecurity = 3` (macro bị disable tuyệt đối) |
| `.docx` đã sạch | không đụng tới |
| `.rtf`, `.dotx`, `.dotm`, `.pdf`, `.xlsx`… | **bỏ qua hoàn toàn** |
| file 1,5 KB chỉ có `drs/` (stub không có `word/document.xml`) | báo `FILE RỖNG, không sửa` |

Mặc định: **quét cả folder con**, **không tạo thư mục sao lưu**, ghi đè tại chỗ (atomic).

## Dùng

**GUI** — nháy đúp EXE (không hiện cửa sổ console đen):

```
Folder: [....\Hồ sơ  công ty]                          [ Chọn... ]
[ ] Sao lưu bản gốc (_quarantine_docx)
┌──────────────────────────────────────────────────────────────┐
│ log realtime                                                 │
└──────────────────────────────────────────────────────────────┘
sẵn sàng                                        [ Thoát ] [ Chạy ]
```

**CLI**:

```powershell
# quét đệ quy 1 folder, sửa tại chỗ
.\Docx-Macro-Repair.exe "D:\Hồ sơ  công ty\Kế hoạch  2026"

# sao lưu bản gốc vào <folder>\_quarantine_docx trước khi sửa
.\Docx-Macro-Repair.exe "D:\A" --backup

# chỉ folder hiện tại, không đệ quy
.\Docx-Macro-Repair.exe "D:\A" --no-recursive

# không convert .doc nhị phân (chỉ xử lý package OOXML)
.\Docx-Macro-Repair.exe "D:\A" --no-word

# xem trước, không ghi
.\Docx-Macro-Repair.exe "D:\A" --dry-run

# chẩn đoán 1 file, in cấu trúc package, không sửa
.\Docx-Macro-Repair.exe --inspect "D:\A\file.docx"
```

Exit code `0` khi không có file lỗi, `1` khi có file lỗi.

> EXE là app GUI nên PowerShell **không chờ** nó xong: `& .\Docx-Macro-Repair.exe "D:\A"` trả về
> prompt ngay. Muốn chờ: `& .\Docx-Macro-Repair.exe "D:\A" | Out-Host` hoặc
> `Start-Process -Wait -NoNewWindow ".\Docx-Macro-Repair.exe" -ArgumentList '"D:\A"'`.
> Trong cmd: `start /wait "" "Docx-Macro-Repair.exe" "D:\A"`.

## Cơ chế sửa

Bỏ khỏi package:

- `word/vbaProject.bin`, `word/vbaData.xml`
- `customUI/*` (ribbon `onLoad` gọi macro)
- `customXml/*` chứa blob base64 / `<pcpp>` / > 256 KB (mẫu đã gặp: 1.032.397 B shellcode)
- `_xmlsignatures/*`, `word/webextensions/*`
- `w:attachedTemplate` trong `word/settings.xml`
- mọi relationship trỏ tới các part trên, và relationship/`Override` trỏ tới part **không còn tồn tại**
  (file bị gỡ dở bằng tay)

Sửa: main content-type trong `[Content_Types].xml` →
`application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml`.

Giữ nguyên: `word/document.xml` **không đổi một byte nào** → text, bảng, style, ảnh, header/footer,
section, page setup y nguyên. `word/embeddings/*` và `word/activeX/*` cũng được giữ (được tham chiếu
inline, xoá sẽ làm Word báo unreadable content) — tool chỉ in cảnh báo.

Sau khi ghi: mở lại zip, kiểm tra CRC từng entry, parse mọi `.xml`/`.rels`, xác nhận main content-type
và không còn part thực thi. Ghi ra file tạm cùng thư mục rồi `os.replace` → không bao giờ để lại file dở.
Chạy lại lần 2 không ghi gì (idempotent). Hỗ trợ Unicode/tiếng Việt nhiều khoảng cách và path > 260 ký tự.

## Giới hạn

- `.doc` nhị phân cần Word cài trên máy; không có Word thì báo lỗi rõ, không sửa bừa.
- File mã hoá bằng mật khẩu: không xử lý (báo rõ), phải mở bằng Word rồi Save As.
- File stub chỉ có `drs/e2oDoc.xml` + `drs/downrev.xml`: **không có `word/document.xml`, không có text**
  → không có gì để phục hồi, phải xin lại file gốc từ người gửi.
- Nếu file đã từng được mở trước khi sửa, macro có thể đã chạy. Tool không diệt malware trên máy —
  chỉ làm sạch file.
- `.docx` đang mở trong Word sẽ báo `PermissionError`, không ghi đè.

## Repo có gì

```
docx_macro_repair.py            # toàn bộ tool: CLI + GUI + logic sửa package
assets/app.ico                  # icon EXE
.github/workflows/release.yml   # CI: build + smoke test + phát hành release
.gitignore
README.md
```

Không có file văn phòng mẫu, không có binary build trong repo (`.gitignore` chặn `*.docx`, `*.docm`,
`*.doc`, `*.exe`, `build/`).

## Build

Local (Windows, Python 3.14+):

```powershell
python -m pip install -U nuitka zstandard
python -m nuitka --standalone --onefile --zig --enable-plugin=tk-inter `
  --windows-console-mode=attach --windows-icon-from-ico=assets/app.ico `
  --windows-company-name=BINH --windows-product-name="Docx Macro Repair" `
  --windows-file-version=1.2.0.0 --windows-product-version=1.2.0.0 `
  --windows-file-description="Docx Macro Repair - docm/doc to docx converter" `
  --include-windows-runtime-dlls=no --assume-yes-for-downloads `
  --output-filename="Docx-Macro-Repair.exe" --output-dir=build docx_macro_repair.py
```

`--windows-console-mode=attach`: nháy đúp không hiện cửa sổ console đen, gọi từ terminal vẫn in log.

## CI/CD

Push lên `main` là workflow tự chạy:

1. đọc `APP_VERSION` trong `docx_macro_repair.py`;
2. smoke test trên source: dựng file docm-đổi-đuôi giả, sửa, kiểm tra không còn part thực thi,
   chạy lần 2 phải idempotent;
3. build EXE onefile bằng Nuitka + zig;
4. kiểm tra metadata và PE subsystem = 2 (GUI);
5. xoá release cũ của cùng version rồi tạo lại, đính `Docx-Macro-Repair.exe`, đặt `make_latest`.

Muốn ra bản mới: sửa `APP_VERSION` trong `docx_macro_repair.py` rồi commit lên `main`.
Nếu không đổi version, release hiện tại chỉ bị thay file EXE bằng bản mới nhất.

## Kiểm chứng đã chạy

- Bộ file thật: `.docx` nhiễm (808.075 B) → 26.986 B, mở lại bằng Word: `HasVBProject=False`,
  5 trang / 1684 từ / 4 bảng; `.doc` nhị phân giữ nguyên 25 trang / 10750 từ / 8 bảng;
  `.docm` và `.doc` giả OOXML đều ra `.docx` sạch.
- `.dotx` không bị chạm; không tạo `_quarantine_docx` khi không bật `--backup`.
- File stub: hash không đổi sau khi chạy.
- Chạy lần 2 trên cùng folder: không file nào bị ghi lại.
