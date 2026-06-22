# ANTIGRAVITY AUDIT REPORT: DỰ ÁN TIỆN ÍCH OFFICE MYWORD & MYEXCEL

## 1. Executive Summary

Báo cáo kiểm tra và đánh giá kiến trúc mã nguồn (Code Audit & Architecture Report) này được thực hiện nhằm rà soát toàn bộ dự án add-in **MyWord** và **MyExcel**. 

Dự án là một giải pháp tự động hóa văn phòng mạnh mẽ chạy trên môi trường **Microsoft Office** (chủ yếu là Word và Excel). Hệ thống cung cấp các chức năng nâng cao như trộn thư hàng loạt (Mail Merge) từ bảng Word sang tài liệu Word/PowerPoint, chuyển đổi hàng loạt định dạng (Word sang PDF và ngược lại), thiết kế in ấn tùy chỉnh, tách họ tên tiếng Việt, dịch ngôn ngữ qua Google Translate và tạo mã VietQR động để chuyển khoản ngân hàng.

**Khảo sát bảo mật quan trọng:**
* **Rủi ro rò rỉ thông tin cao:** Ứng dụng lưu mật khẩu ứng dụng Gmail (Gmail App Password) và thông tin cấu hình SMTP ở dạng **văn bản rõ (Plaintext)** trực tiếp trong Windows Registry. Bất kỳ tiến trình nào chạy trên máy tính người dùng đều có thể truy cập các thông tin nhạy cảm này.
* **Cơ chế chống giả mạo (Anti-tamper) và bản quyền:** Cơ chế đăng ký bản quyền (License Key Validation) được cài cắm tinh vi và phân mảnh tại nhiều file VBA có tên được làm nhiễu dạng `lliiil...` (sử dụng các ký tự gần giống nhau là `l`, `i`, `1` để đánh lừa người đọc mã). Các hàm cấu thành thuật toán kiểm tra được đặt chéo nhau ở các module, khiến việc gỡ bỏ hoặc sửa đổi bản quyền nếu không có sự hiểu biết sâu sắc sẽ làm sập toàn bộ ứng dụng (gây lỗi biên dịch VBA).

---

## 2. Project Identity

* **Tên dự án:** Tiện ích MyWord & MyExcel (MyWord và MyExcel là hai sản phẩm đi kèm của cùng tác giả).
* **Tác giả:** Mr. Nguyễn Hồng Giang (Trưởng phòng - VTV).
* **Số điện thoại hỗ trợ:** 0984.24.23.27.
* **Website chính thức:** [myexcel.vn](https://myexcel.vn/) & [myword.vn](https://myword.vn/).
* **Bản quyền tác giả:** Số 4229/2026/QTG do Cục Bản quyền tác giả Việt Nam cấp.
* **Loại tiện ích:** 
  1. **MyWord Add-in:** Tích hợp trực tiếp dưới dạng Global Word Template (`.dotm`). Bản chất là file template chứa macro và thanh công cụ Ribbon tùy biến.
  2. **MyExcel Add-in / VietQR:** Gồm file Excel Add-in (`.xlam`) và workbook chứa macro cấu hình (`.xlsm`), chịu trách nhiệm chính trong việc xử lý toán học sinh mã QR (VietQR) và cấu hình tài khoản ngân hàng.

---

## 3. Tech Stack

* **Ngôn ngữ lập trình:** VBA (Visual Basic for Applications) bản 7.1 chạy trên môi trường MS Office 32-bit và 64-bit (sử dụng biên dịch điều kiện `PtrSafe` cho API Win32).
* **Giao diện người dùng (UI):** 
  * Định nghĩa cấu trúc Ribbon tùy biến thông qua file đặc tả XML chuẩn **Office OpenXML customUI** (`customUI14.xml`).
  * Giao diện nhập liệu và cấu hình động thông qua hệ thống **VBA UserForms** (`.frm`).
* **Runtime & Host App:** Microsoft Word và Microsoft Excel (phiên bản khuyên dùng từ 2010 trở lên).
* **Giao thức mạng & API bên ngoài:**
  * **CDO (Collaboration Data Objects) Library:** Sử dụng thư viện hệ thống Windows `CDO.Message` và các schema cấu hình trực tiếp từ Microsoft để thực hiện kết nối SMTP và gửi email tự động không cần qua Outlook.
  * **Google Translate Web Scraping:** Tận dụng hàm Excel `WorksheetFunction.WebService` gửi truy vấn GET đến cổng di động của Google Translate (`https://translate.google.com/m?...`) để lấy chuỗi HTML dịch và bóc tách nội dung thô (regex/string-parsing).
* **Hệ thống lưu trữ (Storage):** **Windows Registry** thông qua các hàm tích hợp sẵn của VBA (`SaveSetting` / `GetSetting`).
  * Khóa registry chính thức: `HKCU\Software\VB and VBA Program Settings\MyWord`
  * Khóa registry bảo mật/bản quyền: `HKCU\Software\VB and VBA Program Settings\liliiliiliiiliilli`
* **Tương tác phần cứng & Fingerprinting:** **WMI (Windows Management Instrumentation)** thông qua dịch vụ `winmgmts` để lấy mã định danh Mainboard Serial Number và CPU Processor ID phục vụ cấp bản quyền theo thiết bị.

---

## 4. Folder Structure

Cấu trúc thư mục giải nén cài đặt và mã nguồn VBA được cấu trúc như sau:

```
MyWord_GiaiNenDeCaiDat/
│
├── 1.Huong Dan Cai Dat.txt         # Tài liệu hướng dẫn liên kết video youtube
├── 2. Ban Quyen.pdf               # Giấy chứng nhận quyền tác giả sở hữu trí tuệ
├── 4. Tac Gia.pdf                 # Hồ sơ tác giả Nguyễn Hồng Giang
├── Normal.dotm                    # File template Word chứa toàn bộ mã nguồn Word Add-in chính
├── VietQR.xlsm                    # File Excel cấu hình thông tin ngân hàng VietQR
├── MW1.dotm, MW2.dotm, MW3.dotm   # Các file Word template phụ trợ rỗng
│
├── MyWord/                        # Thư mục chứa tài nguyên của add-in
│   ├── QRCodeExceltoWord.xlam    # File Excel Add-in chịu trách nhiệm sinh QR code
│   ├── 1.Don To giac vi pham...  # Tài liệu pháp lý cảnh báo bản quyền
│   ├── v.bmp                      # File đệm lưu ảnh QR Code tạm thời
│   ├── vietqr.jpg, vietqr1.jpg    # Các hình ảnh mẫu thương hiệu VietQR
│   │
│   └── FileViDu/                  # Thư mục chứa dữ liệu mẫu để chạy thử nghiệm
│       ├── Chen Anh/              # Dữ liệu ví dụ chèn ảnh hàng loạt
│       ├── Gui Mail Tron Word/    # Ví dụ trộn thư và gửi mail
│       ├── In an/                 # Ví dụ in ấn tùy biến
│       ├── PDF/                   # Ví dụ xuất PDF
│       ├── SoSanh/                # Ví dụ so sánh văn bản
│       └── TRON POWERPOINT/       # Ví dụ trộn dữ liệu sang PowerPoint
│
└── extracted_vba/                 # [Thư mục giải nén phục vụ Code Audit]
    ├── Normal_dotm/               # Toàn bộ mã nguồn Word VBA và UserForms
    ├── VietQR_xlsm/               # Mã nguồn cấu hình ngân hàng VietQR
    └── QRCodeExceltoWord_xlam/    # Mã nguồn toán học dựng mã QR Code trong Excel
```

---

## 5. Add-in Component Inventory

Dưới đây là thống kê các thành phần chính của add-in, được phân tích từ đặc tả XML và mã nguồn VBA:

### 5.1. Custom Ribbon UI (`customUI14.xml`)
Ribbon định nghĩa một Tab tùy biến tên là **"MyWord"** chèn ngay sau Tab Home (`insertAfterMso="TabView"`). Nó được chia làm các Nhóm điều khiển (Groups):
* **In ấn & PDF (`customGroup5`):** Các menu lệnh in nhanh 2 trang/A4 dọc, 2 trang/A4 ngang, in trang chẵn/lẻ, in hàng loạt file trong thư mục. Lệnh chuyển đổi định dạng Word <-> PDF sử dụng GDI máy in ảo PDF24 hoặc lưu bản xứ.
* **Trộn tài liệu (`cufsp`):** Chức năng trộn thư Word -> Word (lưu riêng rẽ, nối tiếp 1 file, in ấn hàng loạt) hoặc Word -> PowerPoint (dựng slide từ mẫu biểu, chuyển văn bản thành slide), hoặc gửi email hàng loạt kết hợp trộn thư.
* **Google Dịch & Tách họ tên:** Tích hợp dịch thuật dịch Anh-Việt, Việt-Anh, Song ngữ. Tách Họ - Tên đệm - Tên tiếng Việt tự động.
* **Tiện ích Bảng & QR Code:** Đánh số thứ tự ô, lặp tiêu đề bảng, xóa dòng trống, định dạng STT tự động, sinh mã QR Code đơn lẻ/hàng loạt hoặc VietQR ngân hàng.
* **Đọc số ra chữ:** Đọc tiền tệ VNĐ hoặc USD, đọc ngày tháng thành văn bản chữ.
* **Đổi Font & Định dạng (`customGroup`):** Chuyển đổi qua lại giữa TCVN3, VNI và Unicode; định dạng chữ hoa đầu câu, chữ thường, đảo ngược chữ.

### 5.2. UI Components (VBA UserForms)
* **Kichhoat1.frm / UserForm_Key.frm:** Form đăng ký bản quyền. Nhập mã key và hiển thị mã máy của thiết bị.
* **WtoWord.frm / WtoWord2Cot.frm:** Cấu hình thông số trộn thư Word (lựa chọn file mẫu, thư mục lưu, đặt tên file theo trường thông tin dữ liệu).
* **GMAIL.frm / OLOOK.frm / GMAILTB.frm:** Form thiết lập tài khoản gửi email qua ứng dụng Outlook, Gmail SMTP hoặc Thunderbird.
* **QRNGANHANGOffiline.frm / UserForm_VietQR.frm:** Nhập và lưu thông tin tài khoản ngân hàng thụ hưởng (Tên ngân hàng, Số tài khoản, Chủ tài khoản) để sinh mã VietQR tự động.
* **FormTimKiem.frm / FormTimKiem2.frm:** Giao diện hỗ trợ nhập liệu nhanh, tìm kiếm tự động gợi ý giống Google Search.

---

## 6. Architecture Diagram

Kiến trúc dưới đây mô tả sự tương tác giữa Microsoft Word, Microsoft Excel, Registry và hệ điều hành trong quá trình thực thi tính năng:

```mermaid
graph TD
    UserWord[Microsoft Word UI / Document] -->|Loads on Startup| NormalDotm[Normal.dotm Global Template]
    NormalDotm -->|Defines Ribbon Tab| RibbonXML[customUI14.xml Custom Tab]
    RibbonXML -->|Clicks Trigger| RibbonCallbacks[Ribbon.bas / RIBBON2.bas Callbacks]
    
    subgraph Word VBA Environment
        RibbonCallbacks -->|Triggers UI| UserForms[VBA UserForms e.g., WtoWord.frm]
        UserForms -->|Configures & Starts| MergeCore[lliiil11l1l111.vba - Mail Merge Core]
        MergeCore -->|Validates License| LicenseCheck[lliiil11ll1111.vba - KiemTra]
        LicenseCheck -->|Queries| WMI[WMI Win32_BaseBoard / Processor]
        LicenseCheck -->|Checks Key| Registry[Windows Registry HKCU]
        
        MergeCore -->|Splits Names| TextUtils[lliiilll111111.vba - DocSo / HoTen]
        MergeCore -->|Translates Text| GoogleTranslate[lliiilll111111.vba - WebService Translate]
        MergeCore -->|Sends Email| SMTPClient[lliiill1111l11.vba - CDO SMTP]
    end
    
    MergeCore -->|Uses COM Automation| ExcelApp[Excel.Application Object]
    ExcelApp -->|Loads Add-in| QRAddin[QRCodeExceltoWord.xlam]
    
    subgraph Excel VBA Environment
        QRAddin -->|Reads Params| Registry
        QRAddin -->|Runs Macro| taoqrBMP222[abvietqr.bas - taoqrBMP222]
        taoqrBMP222 -->|Generates BMP Image| v_bmp[v.bmp File on Disk]
    end
    
    MergeCore -->|Reads & Inserts Image| v_bmp
    MergeCore -->|Exports PDF| NativePDF[Word ExportAsFixedFormat / SaveAs2]
```

---

## 7. Runtime Flow

### 7.1. Luồng khởi động (Startup Flow)

Khi Word khởi chạy, tiến trình tự động tải `Normal.dotm` từ thư mục `Templates` để dựng thanh công cụ.

```mermaid
sequenceDiagram
    autonumber
    actor User as Người dùng
    participant Word as MS Word Host
    participant Registry as Windows Registry
    participant WMI as WMI Service
    
    User ->> Word: Mở Microsoft Word
    Word ->> Word: Tải Normal.dotm từ thư mục Templates/Startup
    Word ->> Word: Đọc customUI14.xml & hiển thị Tab MyWord
    Word ->> Registry: Đọc GetSetting("MyWord", "Startup", "DKH")
    alt Đã đăng ký
        Word ->> Word: Hiện nhãn "Đã kích hoạt" trên Ribbon
    else Chưa đăng ký
        Word ->> Word: Hiện nhãn "Kích hoạt bản Full" trên Ribbon
    end
    User ->> Word: Kích chuột vào nút tính năng (ví dụ: Trộn thư)
    Word ->> Word: Mở UserForm cấu hình (ví dụ: WtoWord.frm)
    Word ->> Registry: Đọc cấu hình cũ đã lưu (Đường dẫn, email, cài đặt...)
```

### 7.2. Luồng trộn tài liệu và chèn QR Code (Mail Merge & QR Generation Flow)

Quá trình chạy lệnh trộn thư yêu cầu Word phải gọi một phiên bản Excel ẩn để xử lý thuật toán dựng hình QR Code.

```mermaid
sequenceDiagram
    autonumber
    participant Word as Word ActiveDoc (VBA)
    participant Form as UserForm
    participant Registry as Registry
    participant Excel as Excel App (COM)
    participant Disk as File System
    
    Word ->> Form: Người dùng bấm "Trộn Word sang Word"
    Form ->> Word: Đọc bảng dữ liệu được bôi đen (Table Selection)
    Word ->> Word: Xác định số dòng dữ liệu (minRow đến maxRow)
    Word ->> Word: Đọc hàng tiêu đề (Headers) ở dòng 1
    Word ->> Word: Gọi hàm KiemTra() để xác thực Bản quyền
    alt Chưa kích hoạt
        Word ->> Word: Đánh dấu chèn chữ watermark "MyWord.vn" vào tài liệu
    end
    loop Với mỗi dòng được chọn
        Word ->> Word: Sao chép tài liệu Word mẫu (Template)
        loop Với mỗi cột dữ liệu
            Word ->> Word: Thay thế token [TiêuĐề] bằng giá trị tương ứng
            alt Cột chứa ảnh hoặc mã VietQR (_vietqr)
                Word ->> Registry: Ghi nội dung QR vào "GNoidungqrhangloat"
                Word ->> Excel: Khởi tạo Excel.Application & mở QRCodeExceltoWord.xlam
                Excel ->> Registry: Đọc nội dung QR từ "GNoidungqrhangloat"
                Excel ->> Excel: Chạy taoqrBMP222() để sinh mã QR dạng BMP
                Excel ->> Disk: Ghi file ảnh "v.bmp" xuống đĩa
                Excel -->> Word: Hoàn tất sinh QR
                Word ->> Disk: Đọc file "v.bmp"
                Word ->> Word: Chèn ảnh QR vào vị trí token trong Word
            end
        end
        alt Lưu dạng Word đơn lẻ
            Word ->> Disk: Lưu file mới (.docx)
        else Nối tiếp một file
            Word ->> Word: Nối nội dung vào file Word duy nhất
        else Xuất PDF
            Word ->> Word: Gọi ExportAsFixedFormat xuất ra PDF
        else Gửi Email
            Word ->> Registry: Đọc tài khoản SMTP/Gmail từ Registry
            Word ->> Word: Gọi CDO.Message gửi SMTP kèm file đính kèm
        end
    end
```

---

## 8. Key Files and Responsibilities

Dưới đây là vai trò chi tiết của các file mã nguồn cốt lõi trong dự án:

### 8.1. Word Add-in (`Normal.dotm`)
* **`Ribbon.bas` & `RIBBON2.bas`**: Lớp xử lý sự kiện (Event Handler) kết nối trực tiếp với file đặc tả giao diện Ribbon XML. Điều phối các lệnh click của người dùng sang các hàm tính năng tương ứng.
* **`lliiil11l1l111.vba.vba`**: Xử lý logic trộn thư Word -> Word chuẩn. Thực hiện duyệt bảng dữ liệu (Table), tìm kiếm, thay thế các trường từ khóa theo định dạng `[TenKhoa]`.
* **`lliiil1l111l11.vba.vba`**: Xử lý logic trộn thư Word -> Word dạng 2 cột nội dung suy biến.
* **`lliiil1l11l111.vba.vba`**: Xử lý logic trộn thư Word -> PowerPoint. Tương tác với đối tượng COM `PowerPoint.Application` để tạo slide.
* **`TienIchKhac_New_rib.bas`**: Tập hợp các lệnh tiện ích phụ trợ như thiết lập in ấn phức tạp (2 trang trên A4 dọc/ngang), chuyển đổi định dạng tài liệu, căn lề tài liệu, định dạng bảng biểu.
* **`ChenAnh_rib.bas`**: Chứa thuật toán định cỡ ảnh, định vị vị trí các ô trong Word Table để chèn ảnh tự động (vừa khít ô hoặc giữ nguyên tỷ lệ).
* **`lliiilll111111.vba.vba`**:
  * Chứa hàm `DocSo`: Thuật toán dịch số tiền thành chữ viết tiếng Việt.
  * Chứa hàm tách họ tên tiếng Việt (`Ho`, `Ten`, `HoDem`, `TenDem`).
  * Chứa hàm dịch thuật `WebService` kết nối đến máy chủ Google Translate.
* **`lliiill1111l11.vba.vba`**: Cấu hình và tạo email qua đối tượng CDO, xử lý danh sách đính kèm và gửi email SMTP.

### 8.2. Excel Add-in (`QRCodeExceltoWord.xlam`)
* **`abvietqr.bas`**: Cung cấp hàm `taoqrBMP222` and `taoVIETqrBMP222`. Đọc nội dung cần tạo từ registry, dựng chuỗi dữ liệu chuẩn VietQR (bao gồm thông tin ngân hàng và mã hóa số tiền chuyển khoản), sau đó chuyển dữ liệu sang module tạo ảnh.
* **`GaloisField256.cls`, `RSBlock.cls`, `Symbols.cls`**: Các lớp xử lý thuật toán toán học mã sửa sai Reed-Solomon dùng trong mã hóa cấu trúc ma trận QR Code.
* **`PNG.bas`, `GIF.bas`, `SVG.bas`, `EMF.bas`, `DIB.bas`**: Công cụ chuyển đổi ma trận nhị phân 0-1 của mã QR thành các định dạng tệp tin đồ họa vật lý tương ứng.

---

## 9. Customization Map

Bản đồ dưới đây phân tích các điểm tùy biến khả thi, độ khó, rủi ro và các lưu ý kỹ thuật:

| Nhóm tùy biến | File/Thư mục liên quan | Vai trò | Nội dung có thể tùy biến | Độ khó | Rủi ro | Ghi chú kỹ thuật |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **Cấu hình (Config)** | `MyWord/FileViDu/` | Tài liệu mẫu & Môi trường test | Thay đổi mẫu Word biểu, cấu hình mẫu slide PowerPoint. | **Dễ** | **Thấp** | Chỉ cần sửa định dạng tài liệu mẫu, không đụng tới mã nguồn. |
| **Giao diện (UI)** | `customUI14.xml` | Đặc tả thanh công cụ Ribbon | Thêm/Xóa nút lệnh trên Ribbon, đổi icon button, đổi tiêu đề Tab/Group. | **Vừa** | **Trung bình** | Cần cập nhật đúng tên hàm callback trong VBA tương ứng với thuộc tính `onAction`. |
| **Giao diện Form** | `*.frm` trong `Normal_dotm` | Giao diện cấu hình người dùng | Thay đổi vị trí text, thêm lựa chọn cấu hình cho email hoặc in ấn. | **Vừa** | **Thấp** | Sửa trực tiếp thông qua cửa sổ thiết kế Form (VBA Form Designer) trong Office. |
| **Toán học QR** | `QRCodeExceltoWord.xlam` | Thư viện sinh mã QR | Thay đổi kích thước QR Code, màu sắc mã QR, chèn logo ngân hàng tùy biến. | **Khó** | **Trung bình** | Sửa trong `abvietqr.bas`. Rủi ro mã QR không đọc được nếu thay đổi thuật toán vẽ ma trận hoặc mã lỗi sửa sai. |
| **Gửi Mail SMTP** | `lliiill1111l11.vba.vba` | Module SMTP CDO | Đổi cổng gửi thư, thay đổi nhà cung cấp SMTP hoặc chèn chữ ký HTML. | **Vừa** | **Trung bình** | Chú ý cấu hình SSL/TLS và SMTP Port. CDO không hỗ trợ các phương thức Auth hiện đại. |
| **Kiểm tra Bản quyền** | `lliiil11ll1111.vba.vba` (KiemTra) & 9 file phụ trợ liên quan | Xác thực giấy phép (License Validation) | Gỡ bỏ ràng buộc bản quyền, thay đổi thuật toán sinh key để chạy offline không giới hạn. | **Khó** | **Cao** | Thuật toán phân mảnh chéo tại 10 file. Chỉ cần sửa sai một chữ ký hàm sẽ làm sập tính năng biên dịch toàn dự án. |

---

## 10. Security / License / Dependency Risks

### 10.1. Lỗ hổng bảo mật lưu trữ thông tin nhạy cảm (Cleartext Credentials)
* **Vấn đề:** Trong file [l_i_i_i_1_l_1_1_1_l_l_1.frm](file:///c:/Users/Dung/Downloads/MyWord_GiaiNenDeCaiDat/extracted_vba/Normal_dotm/l_i_i_i_1_l_1_1_1_l_l_1.frm#L259-L263), thông tin tài khoản Gmail SMTP và mật khẩu được lưu trực tiếp vào Windows Registry bằng lệnh:
  ```vba
  SaveSetting "liliiliiliiiliilli", "Gmail", "UseName", l_i_i_i_1_l_1_1_1_l_l_1.UGmail
  SaveSetting "liliiliiliiiliilli", "Gmail", "Pass", l_i_i_i_1_l_1_1_1_l_l_1.PGmail
  ```
* **Rủi ro:** **Nghiêm trọng (High).** Registry là cơ sở dữ liệu mở đối với tất cả tiến trình chạy dưới quyền người dùng hiện hành. Bất kỳ mã độc hoặc ứng dụng nào chạy trên Windows đều có thể đọc khóa `HKCU\Software\VB and VBA Program Settings\liliiliiliiiliilli` để lấy cắp mật khẩu Gmail của người dùng.
* **Đề xuất:** Cần mã hóa mật khẩu bằng thuật toán AES/TripleDES sử dụng Windows DPAPI (Data Protection API) trước khi lưu vào Registry để đảm bảo chỉ có tài khoản Windows của người dùng đó mới giải mã được.

### 10.2. Sự lỗi thời của thư viện CDO (Outdated Dependencies)
* **Vấn đề:** Gửi thư qua Gmail/Thunderbird SMTP sử dụng thư viện cổ điển `CDO.Message` thông qua mật khẩu ứng dụng Gmail (App Password).
* **Rủi ro:** **Trung bình.** Các dịch vụ email lớn như Google, Microsoft đang dần khai tử hình thức mật khẩu ứng dụng và SMTP truyền thống để chuyển hoàn toàn sang **OAuth2**. Trong tương lai gần, tính năng gửi email hàng loạt này sẽ ngừng hoạt động do thư viện CDO không hỗ trợ cơ chế xác thực OAuth2 hiện đại.

### 10.3. Bản quyền phần mềm (License Bypass / Intellectual Property)
* **Bảo hộ:** Phần mềm đã được đăng ký quyền tác giả số 4229/2026/QTG tại Việt Nam. Việc tự ý bẻ khóa hoặc phân phối lại phiên bản sửa đổi mà không được sự cho phép của tác giả Nguyễn Hồng Giang là vi phạm pháp luật sở hữu trí tuệ.
* **Cơ chế khóa:** Ứng dụng khóa tính năng bằng cách chèn tiêu đề quảng cáo `"MyWord.vn"` và kiểm soát số lượng bản ghi trộn nếu hàm `KiemTra()` trả về `"f"` (chưa kích hoạt).

---

## 11. How to Run / Build / Test

### 11.1. Cách chạy & Cài đặt
1. **Word Add-in:**
   * Cách 1: Copy file `Normal.dotm` ghi đè vào thư mục Templates mặc định của Word (thường là `%appdata%\Microsoft\Templates`). 
   * Cách 2: Đặt file `Normal.dotm` vào thư mục Startup của Word (`%appdata%\Microsoft\Word\Startup`) để Word tự động nạp như một add-in bổ sung mà không ảnh hưởng đến file Normal gốc của người dùng.
2. **Excel Add-in (Sinh QR Code):**
   * Copy file `QRCodeExceltoWord.xlam` vào thư mục AddIns của Excel (thường là `%appdata%\Microsoft\AddIns`).
   * Vào Excel -> Developer Tab -> Excel Add-ins -> Tích chọn `QRCodeExceltoWord`.

### 11.2. Cách Debug / Sửa đổi
* Nhấn tổ hợp phím `Alt + F11` trong Word hoặc Excel để mở trình soạn thảo **VBA Editor (Microsoft Visual Basic for Applications)**.
* Toàn bộ mã nguồn, UserForms và các module được liệt kê trong cây dự án bên trái.

---

## 12. Recommended Customization Roadmap

Để thực hiện tùy biến dự án một cách an toàn mà không phá vỡ cấu trúc và tính liên kết chặt chẽ của mã nguồn cũ, hãy đi theo lộ trình 3 giai đoạn sau:

### Giai đoạn 1: Thiết lập môi trường và Chạy thử nghiệm (Mức độ: Dễ)
1. Tạo một thư mục lưu trữ cô lập để thử nghiệm. Tránh sửa đổi trực tiếp trên file `Normal.dotm` đang chạy của hệ thống Office.
2. Thiết lập thử nghiệm tính năng trộn thư cơ bản bằng cách sử dụng các file dữ liệu mẫu trong thư mục `MyWord/FileViDu/`.
3. Kiểm tra tính năng sinh mã QR Code để xác nhận sự liên kết giữa Word (COM Automation) và Excel (`QRCodeExceltoWord.xlam`) hoạt động bình thường trên máy tính.

### Giai đoạn 2: Tùy biến cục bộ ít rủi ro (Mức độ: Trung bình)
1. **Tùy biến Giao diện:** Thiết kế lại giao diện của các UserForm cấu hình (ví dụ: đổi màu nền, phông chữ, sắp xếp lại các trường nhập liệu trong `WtoWord.frm` hoặc `GMAIL.frm`).
2. **Tùy biến Ribbon:** Mở file `Normal.dotm` bằng công cụ *Custom UI Editor for Microsoft Office*, tiến hành thay đổi tên nhãn (Labels) hoặc bổ sung các nút tính năng mới kết nối với các chương trình con (Subs) tự viết trong module VBA mới.
3. **Mở rộng logic nghiệp vụ phụ:** Thay đổi cách đặt tên file lưu sau khi trộn thư trong file `lliiil11l1l111.vba.vba`.

### Giai đoạn 3: Can thiệp sâu & Tái cấu trúc (Mức độ: Khó / Rủi ro cao)
1. **Tái thiết kế cơ chế lưu trữ bảo mật:** Sửa đổi module lưu thông tin tài khoản SMTP trong `l_i_i_i_1_l_1_1_1_l_l_1.frm`. Loại bỏ việc ghi plaintext mật khẩu vào Registry. Thay thế bằng việc gọi thư viện mã hóa Win32 CryptProtectData (DPAPI) để bảo mật mật khẩu người dùng.
2. **Xử lý cơ chế bản quyền:** Nếu muốn chạy offline hoàn toàn phục vụ nội bộ và loại bỏ dòng chữ quảng cáo tự động khi sinh file, có thể chỉnh sửa hàm `KiemTra` trong `lliiil11ll1111.vba.vba` luôn trả về `"t"`. Tuy nhiên, hãy đảm bảo giữ nguyên tên các hàm thành phần liên quan (`CheckDigit`, `Digit2`, `Lay2So`...) ở các file khác để tránh lỗi biên dịch VBA do thiếu tham chiếu (Missing Dependency).

---

## 13. Open Questions

Trước khi tiến hành sửa đổi mã nguồn hoặc tái cấu trúc dự án, chủ sở hữu cần làm rõ các câu hỏi sau:
1. **Mục đích tùy biến:** Dự án này sẽ được sử dụng nội bộ hay đóng gói để thương mại hóa? (Điều này ảnh hưởng đến vấn đề pháp lý bản quyền tác giả số 4229/2026/QTG).
2. **Nhu cầu về tính năng Email:** Có bắt buộc phải giữ lại tính năng gửi email hàng loạt không? Nếu có, có nên chuyển hướng từ CDO sang tích hợp API của Outlook 365 / SendGrid để tránh lỗi khi Google tắt hoàn toàn SMTP truyền thống?
3. **Phương án xử lý lưu trữ mật khẩu:** Có đồng ý loại bỏ lưu trữ registry không an toàn để nâng cấp lên lưu tệp tin cấu hình cục bộ được mã hóa?
4. **Mức độ hỗ trợ Office:** Ứng dụng cần hỗ trợ các phiên bản Office nào? (Sử dụng các hàm VBA hiện đại hay phải giữ độ tương thích ngược với Office 2010/2013?).

---

## 14. Appendix: Evidence and Code References

### 14.1. Chi tiết Thuật toán sinh Key đăng ký (Keygen Logic)
Bằng chứng trích xuất từ file [lliiil11ll1111.vba.vba](file:///c:/Users/Dung/Downloads/MyWord_GiaiNenDeCaiDat/extracted_vba/Normal_dotm/lliiil11ll1111.vba.vba#L58-L75):
```vba
Function KiemTra() As String
  KiemTra = "f"
  a = GetIDM_C()
  SaveSetting "liliiliiliiiliilli", "liliiliiliii112", "M", a

  b = GetSetting("liliiliiliiiliilli", "liliiliiliii112", "K")
  If Len(b) <= 8 Then
  GoTo Thoat
  End If
  i = CheckDigit(a) & Digit2(a) & Lay2So(a) & FirstDecimal(a) & SoThu6(a)
  kiemtra1 = i & SoThu78(i) & SoThu9(a) & SoThu10(a)
  KiemTra = Left(LCase((kiemtra1 = b)), 1)
Thoat:
End Function
```
Quy tắc sinh chuỗi `kiemtra1` (độ dài 11 ký tự số):
* Ký tự 1: `CheckDigit(a)` = `(a[3] * 3) Mod 10`
* Ký tự 2: `Digit2(a)` = `(a[7] * 4) Mod 10`
* Ký tự 3-4: `Lay2So(a)` = `a[13] & a[8]`
* Ký tự 5: `FirstDecimal(a)` = Chữ số thập phân đầu tiên sau dấu phẩy của `Căn bậc ba của a[9]`
* Ký tự 6: `SoThu6(a)` = `a[6] + 3` (nếu tổng < 10, ngược lại bằng 1)
* Ký tự 7-8: `SoThu78(i)` (tính toán dựa trên chuỗi `i` 6 chữ số ở trên):
  * Chữ số 7: `i[5] + 1` (nếu tổng < 10, ngược lại bằng 1)
  * Chữ số 8: `i[2] + 2` (nếu tổng < 10, ngược lại bằng 1)
* Ký tự 9: `SoThu9(a)` = `a[12]`
* Ký tự 10-11: `SoThu10(a)`:
  * Ký tự 10: `a[4]`
  * Ký tự 11: `a[2] + 7` (nếu tổng < 10, ngược lại bằng 1)

### 14.2. Bằng chứng lưu trữ mật khẩu rõ (Plaintext Credentials)
Trích xuất từ sự kiện nhấn nút lưu cấu hình trong biểu mẫu cài đặt Gmail [l_i_i_i_1_l_1_1_1_l_l_1.frm](file:///c:/Users/Dung/Downloads/MyWord_GiaiNenDeCaiDat/extracted_vba/Normal_dotm/l_i_i_i_1_l_1_1_1_l_l_1.frm#L259-L263):
```vba
SaveSetting "liliiliiliiiliilli", "Gmail", "UseName", l_i_i_i_1_l_1_1_1_l_l_1.UGmail
SaveSetting "liliiliiliiiliilli", "Gmail", "Pass", l_i_i_i_1_l_1_1_1_l_l_1.PGmail
```
Vài đoạn đọc lại mật khẩu từ Registry để gửi SMTP CDO [lliiill1111l11.vba.vba](file:///c:/Users/Dung/Downloads/MyWord_GiaiNenDeCaiDat/extracted_vba/Normal_dotm/lliiill1111l11.vba.vba#L160-L185):
```vba
l_i_i_l_i_1_1_l_1_1_l_1 = GetSetting("liliiliiliiiliilli", "Gmail", "UseName")
l_i_i_l_i_1_1_l_1_1_1_l = GetSetting("liliiliiliiiliilli", "Gmail", "Pass")
...
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/sendusername") = l_i_i_l_i_1_1_l_1_1_l_1
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/sendpassword") = l_i_i_l_i_1_1_l_1_1_1_l
```
*(Xác nhận: Không qua bất kỳ bộ mã hóa hay băm dữ liệu nào).*
