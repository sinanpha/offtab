# offtab-core

Logic thuần của OffTab. Không chứa code Win32.

## Quy tắc crate

`offtab-core` không được phụ thuộc vào crate `windows` hoặc bất kỳ binding Win32 nào, trực tiếp hoặc gián tiếp. Mọi code Win32 nằm trong `offtab-host`.

Kiểm tra bằng PowerShell (kết quả mong đợi: không có dòng nào):

```powershell
cargo tree -p offtab-core | Select-String windows
```
