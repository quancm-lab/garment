# PRD — HỆ THỐNG QUẢN LÝ SẢN XUẤT MAY (Garment ERP)

| | |
|---|---|
| **Phiên bản** | 1.0 (bản thảo để khách duyệt) |
| **Ngày lập** | 30/07/2026 |
| **Nguồn đầu vào** | `TÀI LIỆU MÔ TẢ NHU CẦU HỆ THỐNG QUẢN LÝ SẢN XUẤT M.docx` (11 mục nhu cầu + phần "Tổng hợp từ meeting" 8 mục) và ảnh mockup dashboard do khách cung cấp |
| **Trạng thái** | Chờ khách hàng xác nhận phạm vi & phân kỳ |

> **Cách đọc tài liệu này**
> - Mỗi quy tắc nghiệp vụ được đánh mã `BR-xx` để tiện tham chiếu khi nghiệm thu và khi báo lỗi.
> - Mục **11. Ma trận truy vết** chứng minh không bỏ sót yêu cầu nào trong tài liệu gốc.
> - Mục **12. Câu hỏi mở** liệt kê các điểm tài liệu gốc chưa nói rõ — **cần khách xác nhận trước khi code**. Những điểm này KHÔNG được suy đoán tuỳ tiện.

---

## 1. Tổng quan

### 1.1 Bối cảnh & vấn đề hiện tại

Xưởng may hiện quản lý sản phẩm, kho vải, định mức và tiến độ sản xuất bằng phương pháp thủ công (Excel / giấy / trao đổi miệng). Ba điểm đau chính rút ra từ tài liệu:

1. **Nhập liệu sản phẩm lặp lại nhiều lần** — mỗi mã hàng có tới 7 size, hiện phải nhập tay từng mã con dù dùng chung ảnh và giá.
2. **Dòng tiền và hàng thực tế lệch nhau** — kế toán đã chi tiền mua vải nhưng vải chưa về kho, phần mềm thông thường không cho ghi nhận, dẫn tới sổ sách không khớp.
3. **Không nhìn được tiến độ tổng thể** — quản lý phải hỏi từng bộ phận mới biết size nào đã may xong, khâu nào đang tắc.

### 1.2 Mục tiêu hệ thống

| # | Mục tiêu | Cách đo lường |
|---|---|---|
| G1 | Giảm thời gian nhập liệu sản phẩm | Nhập 1 mã gốc sinh ra đủ dải mã con; thời gian tạo 1 mã hàng < 2 phút |
| G2 | Kế toán ghi nhận được chi phí ngay cả khi hàng chưa về | 100% khoản chi mua vải có phiếu tương ứng (kể cả trạng thái Treo) |
| G3 | Quản lý xem toàn bộ tiến độ trên **một màn hình duy nhất** | Không phải click quá 1 lớp để thấy trạng thái mọi công đoạn của đơn |
| G4 | Không bao giờ thiếu vải khi vào chuyền | Mọi lệnh sản xuất đều được đối chiếu định mức vs tồn kho trước khi chạy |
| G5 | Phát hiện điểm nghẽn sớm | Hệ thống tự bôi đỏ công đoạn chậm nhất, không cần người tự tính |
| G6 | Không quên việc do trôi tin nhắn | Mọi nhắc việc `@tên` tạo thông báo tồn tại đến khi người nhận xử lý |

### 1.3 Đối tượng sử dụng

Ước tính **10–20 người dùng**, đa số là công nhân/tổ trưởng thao tác nhanh trên tablet hoặc máy tính đặt tại xưởng. Hệ quả thiết kế: giao diện phải **to, ít bước, ít gõ phím**, thao tác chính là **bấm đổi trạng thái**.

### 1.4 Giả định & ràng buộc

| Mã | Nội dung |
|---|---|
| C1 | **Không quản lý nhà cung cấp vải** — khách tự làm việc với NCC bên ngoài hệ thống (tài liệu gốc, mục 6). |
| C2 | **Không theo dõi chuyền may** và **không dùng bảng kéo thả** (tài liệu gốc, mục 7 & 10). Đây là yêu cầu tường minh, không phải hạn chế kỹ thuật. |
| C3 | Ngân sách khách nêu: *"khoảng vài chục triệu VNĐ"*. Xem mục **10** để biết phần này ảnh hưởng thế nào tới phạm vi. |
| C4 | Khách đang **cân nhắc giữa viết mới và mua phần mềm có sẵn**. Xem mục **9.3** để có căn cứ quyết định. |
| C5 | Toàn bộ giao diện, dữ liệu, báo cáo bằng **tiếng Việt có dấu (UTF-8)**. |
| C6 | Hệ thống chạy trên trình duyệt (web), không phát triển app mobile native trong phạm vi này. |

### 1.5 Thuật ngữ

| Thuật ngữ | Giải thích |
|---|---|
| **Mã gốc** | Mã của một mẫu sản phẩm, chưa phân size. VD: `A2401D` |
| **Mã con (variant)** | Mã sản phẩm cụ thể theo size (và màu). VD: `A2401D-S` |
| **BOM / Định mức** | Lượng vải & phụ liệu tiêu hao chuẩn để làm ra 1 đơn vị sản phẩm |
| **Phiếu Treo** | Phiếu nhập kho đã ghi nhận về mặt tiền nhưng **chưa duyệt nhập vật lý** — hàng chưa về kho |
| **Xuất âm** | Cho phép tồn kho xuống dưới 0 khi xuất vải mà phiếu nhập còn đang Treo |
| **Đơn Treo** | Đơn hàng bị giữ lại, chưa được vào sản xuất vì chưa đủ nguyên phụ liệu |
| **Công đoạn (stage)** | Một bước trong chuỗi sản xuất: Cắt & Cấp vải → In/Thêu/Đính → May → Ủi/Hoàn thiện → Đóng gói |
| **Flat UI** | Giao diện phẳng: toàn bộ tiến trình hiển thị trên một màn hình tổng quan, không phải click sâu nhiều lớp |
| **Đơn bán lẻ / bán buôn** | Hai luồng đơn tách riêng giao diện và phân quyền để tránh rối mắt |

---

## 2. Vai trò & Phân quyền

### 2.1 Danh sách vai trò

| Vai trò | Mô tả | Ghi chú từ tài liệu |
|---|---|---|
| **Giám đốc / Admin** | Xem toàn bộ, duyệt phiếu mua, xem báo cáo tài chính | Báo cáo tài chính kho là dành riêng cho Giám đốc |
| **Quản lý sản xuất** | Tạo & điều phối lệnh sản xuất, phân công người phụ trách, xem màn hình tổng quan | |
| **Kế toán** | Tạo phiếu nhập (kể cả Treo), theo dõi dòng tiền, xem giá trị nhập/xuất/tồn | Là vai trò phát sinh nhu cầu phiếu Treo & xuất âm |
| **Thủ kho** | Duyệt nhập/xuất thực tế, kiểm kê, import Excel | |
| **Sales** | Tạo & theo dõi đơn hàng của mình, nhận hàng từ xưởng | Đơn hàng có trường "nhân viên sales" |
| **Thợ cắt** | Nhận phân công cắt & cấp vải, đổi trạng thái công đoạn | **Có 4 thợ cắt, phải chỉ định người phụ trách** |
| **Thợ may** | Nhận phân công may, đổi trạng thái công đoạn | **Phải ghi rõ người thực hiện** |
| **Bộ phận thêu / đính** | Nhận cảnh báo sớm để mua phụ liệu, đổi trạng thái công đoạn | |
| **Bộ phận hoàn thiện / đóng gói** | Ủi, kiểm, đóng gói, nhập kho thành phẩm | |

### 2.2 Ma trận phân quyền

Ký hiệu: **C**=Tạo · **R**=Xem · **U**=Sửa · **D**=Xoá · **A**=Duyệt · **S**=Đổi trạng thái công đoạn được phân công · `—`=Không có quyền

| Chức năng | Giám đốc | QL sản xuất | Kế toán | Thủ kho | Sales | Thợ cắt | Thợ may | Thêu/Đính | Hoàn thiện |
|---|---|---|---|---|---|---|---|---|---|
| Sản phẩm & mã vạch | CRUD | R | R | R | R | R | R | R | R |
| Kho — tạo phiếu nhập | R | — | C R U | C R U | — | — | — | — | — |
| Kho — **duyệt** phiếu nhập/xuất | A | — | — | A | — | — | — | — | — |
| Định mức (BOM) | CRUD | CRU | R | R | R | R | R | R | R |
| Phiếu đề xuất mua hàng | R **A** | C R | C R | R | — | — | — | — | — |
| Đơn **bán lẻ** | R | CRU | R | R | CRU | R | R | R | R |
| Đơn **bán buôn** | R | CRU | R | R | CRU | R | R | R | R |
| Lệnh sản xuất | R | CRUD | R | R | R | R | R | R | R |
| Đổi trạng thái công đoạn | U | U | — | — | — | S | S | S | S |
| Ghi chú (pop-up comment) | CRU | CRU | CRU | CRU | CRU | CRU | CRU | CRU | CRU |
| Báo cáo tiến độ | R | R | R | R | R | — | — | — | — |
| **Báo cáo tài chính kho** | R | — | R | — | — | — | — | — | — |
| Chat nội bộ | CR | CR | CR | CR | CR | CR | CR | CR | CR |
| Quản trị người dùng | CRUD | — | — | — | — | — | — | — | — |

### 2.3 Hai nguyên tắc phân quyền bắt buộc

- **`BR-00a` — Tách người nhập / người duyệt.** Người tạo phiếu nhập kho **không được** tự duyệt phiếu của chính mình. Hệ thống chặn ở tầng nghiệp vụ, không chỉ ẩn nút.
- **`BR-00b` — Phân quyền theo loại đơn.** Tài khoản được gán quyền truy cập riêng cho **Đơn bán lẻ** và/hoặc **Đơn bán buôn**. Người chỉ có quyền bán lẻ không nhìn thấy dữ liệu bán buôn ở bất kỳ màn hình nào, kể cả báo cáo.

---

## 3. Đặc tả 7 Module

---

## M1 — Quản lý Sản phẩm (Product Management)

### Mục tiêu
Tạo và quản lý sản phẩm may; tự động sinh dải mã con theo size; in tem mã vạch dán lên hàng hoá.

### User story

| ID | Story |
|---|---|
| M1-US1 | Là **nhân viên nhập liệu**, tôi muốn nhập **một** mã gốc + ảnh + giá và hệ thống tự sinh ra tất cả mã con theo size, để không phải gõ lặp lại 7 lần. |
| M1-US2 | Là **nhân viên**, tôi muốn đính kèm ảnh chụp và file thiết kế (.ai/.pdf) vào sản phẩm, để bộ phận cắt/may xem đúng mẫu. |
| M1-US3 | Là **thủ kho**, tôi muốn in tem mã vạch có đủ 4 thông tin để dán lên sản phẩm, phục vụ quét khi xuất nhập. |
| M1-US4 | Là **thủ kho**, tôi muốn dùng máy quét mã vạch để tra cứu sản phẩm thay vì gõ tay mã. |

### Business rules

| Mã | Quy tắc |
|---|---|
| **BR-01** | Người dùng nhập **mã gốc** (VD `A2401D`), **tên sản phẩm** (VD "Áo đỏ hoa vai"), **giá bán** (VD `150.000 VNĐ`), **ảnh**. |
| **BR-02** | Hệ thống hiển thị dải size dạng **checkbox** (`XS, S, M, L, XL, XXL, 3XL`); khi tick, tự sinh mã con theo mẫu `{mã gốc}-{size}` → `A2401D-XS`, `A2401D-S`, … `A2401D-3XL`. |
| **BR-03** | Toàn bộ mã con **dùng chung một hình ảnh và một mức giá bán** với mã gốc. Sau khi sinh, vẫn cho phép sửa giá riêng của từng mã con nếu cần (ghi log ai sửa). |
| **BR-04** | Mã gốc là **duy nhất** toàn hệ thống. Nếu trùng, chặn và báo lỗi rõ ràng. |
| **BR-05** | Mỗi sản phẩm cho phép đính kèm **nhiều ảnh** và **nhiều file thiết kế** (`.ai`, `.pdf`, `.psd`, `.cdr`); giới hạn dung lượng mỗi file — xem mục 8. |
| **BR-06** | **Tem mã vạch bắt buộc đủ 4 trường**, không được thiếu trường nào: (1) mã code sọc, (2) mã sản phẩm con `A2401D-S`, (3) diễn giải tên ngắn gọn "Áo đỏ hoa vai", (4) giá tiền `150.000 VNĐ`. |
| **BR-06b** | Mã code sọc sinh tự động từ mã sản phẩm con; hệ thống kết nối máy in tem và hỗ trợ đọc từ máy quét mã vạch (máy quét hoạt động như bàn phím — con trỏ đặt ở ô tìm kiếm là quét được). |

### Màn hình & thao tác
- **Danh sách sản phẩm** — bảng: ảnh · mã gốc · tên · giá · số mã con · trạng thái. Có tìm kiếm, lọc, và ô quét mã vạch.
- **Form tạo/sửa sản phẩm** — 3 khối cạnh nhau (theo ảnh mockup):
  1. *Thông tin sản phẩm gốc*: mã gốc, tên, giá bán, upload ảnh, khu vực file đính kèm.
  2. *Tự động sinh mã theo size*: danh sách checkbox size ⇄ cột mã con sinh ra theo thời gian thực.
  3. *Xem trước tem mã vạch*: hiển thị đúng 4 trường + nút **"In tem"** + nút **"Lưu sản phẩm"**.

### Tiêu chí nghiệm thu
- [ ] Tick 7 size → sinh đúng 7 mã con đúng định dạng `A2401D-{size}`, dùng chung ảnh và giá.
- [ ] Bỏ tick một size → mã con tương ứng biến mất khỏi danh sách chờ lưu.
- [ ] Nhập trùng mã gốc → bị chặn kèm thông báo.
- [ ] Upload được file `.ai` và `.pdf`, tải về lại đọc được.
- [ ] Tem in ra hiển thị đủ 4 trường; quét lại bằng máy quét ra đúng mã sản phẩm con.

---

## M2 — Quản lý Kho (Inventory Management)

### Mục tiêu
Quản lý 3 kho — **kho vải (NVL)**, **kho phụ liệu**, **kho thành phẩm** — với quy trình duyệt, nhập liệu hàng loạt bằng Excel, và hai cơ chế đặc thù: **phiếu Treo** và **xuất âm**.

### User story

| ID | Story |
|---|---|
| M2-US1 | Là **thủ kho**, tôi muốn import hàng loạt danh mục vải bằng file Excel kèm hình ảnh, để khỏi nhập tay hàng trăm dòng. |
| M2-US2 | Là **kế toán**, tôi muốn tạo phiếu nhập ở trạng thái **"Treo"** khi đã thanh toán tiền vải nhưng vải chưa về kho, để sổ sách phản ánh đúng dòng tiền. |
| M2-US3 | Là **quản lý sản xuất**, tôi muốn vẫn xuất được vải cho lệnh sản xuất dù tồn kho hệ thống về âm, để sản xuất không bị chặn bởi thủ tục giấy tờ. |
| M2-US4 | Là **thủ kho**, tôi muốn phiếu phải qua bước **duyệt** trước khi ảnh hưởng tồn kho thực tế, để tránh nhập sai. |
| M2-US5 | Là **thủ kho**, tôi muốn hệ thống tự sinh mã & mã vạch cho thành phẩm nhập kho, để dán tem và quét khi xuất. |

### Business rules

| Mã | Quy tắc |
|---|---|
| **BR-07** | Hệ thống quản lý **3 kho tách biệt**: kho vải (NVL), kho phụ liệu, kho thành phẩm. Mỗi kho có danh mục hàng và tồn riêng. |
| **BR-08** | Mỗi mặt hàng vải/phụ liệu cho phép **đính kèm hình ảnh** để nhận diện. |
| **BR-09** | **Import Excel hàng loạt**: hệ thống cung cấp file mẫu tải về; import phải có bước xem trước (preview) + báo lỗi theo dòng trước khi ghi vào DB. |
| **BR-10** | **Phiếu nhập có các trạng thái**: `Nháp` → `Treo (chưa nhập)` → `Đã duyệt` → (`Đã huỷ`). |
| **BR-11** | **Phiếu Treo** = đã ghi nhận **giá trị tiền** vào báo cáo tài chính nhưng **KHÔNG cộng vào tồn kho vật lý**. Dùng cho trường hợp đã chi tiền, hàng chưa về. Hiển thị **bôi màu vàng** trong danh sách phiếu. |
| **BR-12** | Chỉ khi phiếu chuyển sang **`Đã duyệt`** thì số lượng mới cộng vào tồn kho vật lý. Người duyệt phải khác người tạo (`BR-00a`). |
| **BR-13** | **Cho phép tồn kho xuất âm.** Khi xuất vải mà tồn không đủ (do phiếu nhập còn Treo), hệ thống **vẫn cho xuất** và ghi tồn về số âm, kèm cảnh báo trực quan. Không chặn thao tác. |
| **BR-14** | Màn hình kho hiển thị song song **2 con số**: *Tồn kho thực tế* (chỉ tính phiếu đã duyệt) và *Tồn kho xuất âm* (VD `-12.430,5 m`) để nhìn ra chênh lệch giữa dòng tiền và hàng thực tế. |
| **BR-15** | Kho thành phẩm: **tự sinh mã sản phẩm** và **sinh mã vạch** khi nhập kho; hỗ trợ import Excel có cột hình ảnh; tích hợp máy quét khi xuất giao khách. |

### Màn hình & thao tác
- **Tabs**: `Tồn kho` · `Nhập kho` · `Xuất kho` · `Chuyển kho`.
- **Bảng phiếu nhập** — cột: mã phiếu · ngày phiếu · loại nhập · nhà cung cấp (nhập tay, không quản lý danh mục — xem C1) · tổng tiền · **trạng thái** · người duyệt. Dòng có trạng thái `Treo (chưa nhập)` **bôi nền vàng**.
- **Box "Tổng quan tồn kho"** — 3 số lớn: *Tổng giá trị* · *Tổng số lượng* · **Tồn kho xuất âm** (hiển thị màu đỏ).
- **Khối chú thích quy tắc** đặt ngay cạnh bảng, giải thích ngắn gọn cho người dùng thế nào là phiếu Treo và xuất âm (theo ảnh mockup).
- Nút **`Import Excel`** và **`Tạo phiếu nhập`** ở góc phải.

### Tiêu chí nghiệm thu
- [ ] Tạo phiếu Treo → tổng tiền nhập trong báo cáo tài chính **tăng**, tồn kho vật lý **không đổi**.
- [ ] Duyệt phiếu Treo → tồn kho vật lý tăng đúng số lượng, có ghi nhận người duyệt + thời điểm.
- [ ] Người tạo phiếu tự bấm duyệt → bị chặn.
- [ ] Xuất 100m khi tồn 0 → hệ thống cho xuất, tồn hiển thị `-100`, có cảnh báo.
- [ ] Import file Excel 100 dòng có 3 dòng lỗi → hiển thị rõ 3 dòng lỗi, cho phép sửa/bỏ qua trước khi ghi.

---

## M3 — Định mức (BOM) & Đề xuất mua hàng (Purchasing)

### Mục tiêu
Thiết lập định mức nguyên vật liệu cho từng mã hàng và tự động tính ra lượng cần mua thêm khi lên lệnh sản xuất.

### User story

| ID | Story |
|---|---|
| M3-US1 | Là **quản lý sản xuất**, tôi muốn khai báo định mức vải/phụ liệu cho từng mã hàng, import được bằng file Excel mẫu. |
| M3-US2 | Là **quản lý sản xuất**, khi lên lệnh sản xuất tôi muốn thấy ngay **3 con số cạnh nhau** — đang có bao nhiêu, cần bao nhiêu, phải mua thêm bao nhiêu — để không phải mở nhiều màn hình đối chiếu. |
| M3-US3 | Là **quản lý sản xuất**, tôi muốn **tự quyết định** số lượng mua thêm (kể cả nhập `0` nếu đã đủ vải), vì tôi biết thực tế kho hơn hệ thống. |
| M3-US4 | Là **giám đốc**, tôi muốn nhận phiếu đề xuất mua hàng để duyệt chi. |

### Business rules

| Mã | Quy tắc |
|---|---|
| **BR-16** | Định mức được khai báo theo **mã hàng** (và có thể theo màu vải), gồm nhiều dòng NVL: mã vải/phụ liệu · tên · đơn vị tính · định mức trên 1 sản phẩm. |
| **BR-17** | Hỗ trợ **upload file mẫu / import Excel** để khai báo định mức hàng loạt. |
| **BR-18** | Khi lên **Lệnh sản xuất**, hệ thống trích xuất và hiển thị **3 cột cạnh nhau**: **(1) Tồn kho hiện tại** · **(2) Định mức yêu cầu** (= định mức/SP × số lượng đơn) · **(3) Đề xuất mua thêm**. |
| **BR-19** | Cột **(3) Đề xuất mua thêm** hệ thống gợi ý mặc định `= max(0, (2) − (1))`, nhưng **người dùng được sửa tay**, kể cả nhập `0` khi tồn kho đã đủ. |
| **BR-20** | Nhấn **"Sinh phiếu đề xuất mua hàng"** → hệ thống tổng hợp **những dòng có cột (3) > 0** thành một *Phiếu đề xuất mua hàng*, chuyển tới cấp quản lý duyệt. Dòng có giá trị `0` bị bỏ qua. |
| **BR-21** | Phiếu đề xuất mua hàng có trạng thái: `Chờ duyệt` → `Đã duyệt` / `Từ chối`. Khi hàng về, phiếu nhập kho có thể tham chiếu ngược lại phiếu đề xuất này. |

### Màn hình & thao tác
- **Tabs**: `Định mức nguyên vật liệu` · `Đề xuất mua hàng`.
- **Bảng đối chiếu 3 cột** — cột: mã vải · tên vải · **định mức (m)** · **tổng nhu cầu** · **tồn kho hiện tại** · **đề xuất mua thêm** *(ô nhập được)* · đơn giá · thành tiền. Dòng thiếu vải tô đỏ nhẹ, dòng đủ vải để trắng.
- Dòng **Tổng cộng** ở cuối bảng.
- Khối hướng dẫn + nút **`Tạo phiếu đề xuất`**, kèm dòng giải thích: *"Sau khi điền số lượng đề xuất, nhấn nút để sinh phiếu chuyển cấp quản lý duyệt."*

### Tiêu chí nghiệm thu
- [ ] Định mức 1,2m/áo × đơn 500 áo → cột (2) hiển thị `600 m`.
- [ ] Tồn kho `450 m` → cột (3) tự gợi ý `150 m`.
- [ ] Sửa cột (3) thành `0` → khi sinh phiếu, dòng đó không xuất hiện trong phiếu.
- [ ] Sinh phiếu → phiếu có trạng thái `Chờ duyệt` và gửi thông báo cho người có quyền duyệt.
- [ ] Import Excel định mức chạy đúng với file mẫu tải từ hệ thống.

---

## M4 — Đơn hàng & Lệnh sản xuất (Order & Production Execution) — **TRỌNG TÂM**

> Đây là module quan trọng nhất và cũng là phần khác biệt lớn nhất so với phần mềm có sẵn trên thị trường.

### Mục tiêu
Quản lý vòng đời đơn hàng và hiển thị **toàn bộ tiến trình sản xuất trên một màn hình phẳng duy nhất**, theo dõi độc lập theo từng **size × màu**.

### User story

| ID | Story |
|---|---|
| M4-US1 | Là **quản lý**, tôi muốn xem toàn bộ tiến trình từ nhận đơn tới hoàn thành trên **một màn hình**, không phải click sâu nhiều lớp. |
| M4-US2 | Là **quản lý**, với đơn buôn nhiều size tôi muốn biết **size nào đã may xong, size nào chưa** — không gộp chung một con số. |
| M4-US3 | Là **thợ may**, tôi muốn bấm một cái để đổi trạng thái công đoạn của mình, và hệ thống tự ghi giờ — tôi không muốn kéo thả hay gõ ngày tháng. |
| M4-US4 | Là **nhân viên**, tôi muốn ghi chú nhanh vào đúng ô công đoạn (VD "chờ in vải") giống như comment trong Excel, thay vì đẻ thêm cột. |
| M4-US5 | Là **sales**, tôi muốn đơn của mình tách riêng khỏi luồng bán buôn để nhìn cho gọn. |

### Business rules

| Mã | Quy tắc |
|---|---|
| **BR-22** | Giao diện **tách riêng Đơn bán lẻ và Đơn bán buôn** (2 tab / 2 màn hình), phân quyền độc lập (`BR-00b`). |
| **BR-23** | **Flat UI**: toàn bộ tiến trình sản xuất hiển thị trên **một màn hình tổng quan duy nhất**. Chi tiết đơn nằm ở panel bên cạnh, không phải điều hướng sang trang khác. |
| **BR-24** | Ma trận theo dõi có **một dòng cho mỗi tổ hợp (màu × size)**. Tiến độ mỗi dòng được tính và hiển thị độc lập. |
| **BR-25** | Các cột công đoạn theo thứ tự: **Cắt & Cấp vải → In/Thêu/Đính → May → Ủi/Hoàn thiện → Đóng gói**, cộng thêm cột **Tiến độ (%)** và cột **Ghi chú**. |
| **BR-26** | Trạng thái mỗi ô công đoạn là **badge màu**: `Chờ xử lý` (xám) · `Đang xử lý` (xanh dương) · `Hoàn thành` (xanh lá) · `Treo` (vàng). |
| **BR-27** | **TUYỆT ĐỐI KHÔNG dùng kéo thả (Drag & Drop) kiểu Kanban.** Chuyển bước bằng cách **click vào badge** → trạng thái chuyển sang bước kế tiếp trong vòng: `Chờ xử lý → Đang xử lý → Hoàn thành`. Trạng thái `Treo` được đặt riêng qua menu chuột phải / menu nhỏ. |
| **BR-28** | Ngay khi đổi trạng thái, hệ thống **tự động ghi Timestamp (ngày + giờ)** và **hiển thị trực tiếp lên bảng theo dõi**, kèm tên người thao tác. |
| **BR-29** | Mọi lần đổi trạng thái được ghi vào **nhật ký không xoá được** (ai · từ trạng thái nào · sang trạng thái nào · lúc nào). |
| **BR-30** | Mỗi ô công đoạn có **icon comment**; click mở **pop-up ghi chú kiểu Excel** để gõ nội dung tự do (VD "chờ in vải", "chờ ép co"). Ô có ghi chú hiển thị dấu hiệu nhận biết. **Không tạo thêm cột trạng thái cho các tình huống lặt vặt.** |
| **BR-31** | Đơn hàng **chưa đủ nguyên phụ liệu** nằm ở trạng thái **`Treo`** và không cho phép bắt đầu công đoạn đầu tiên. Khi đủ NVL, cho phép hoàn thành đơn và tạo **lệnh xuất kho phục vụ sản xuất**. |
| **BR-32** | Khi tạo đơn, hệ thống **tự động**: đề xuất số lượng vải theo định mức → so sánh tồn kho → hiển thị loại vải **đủ / thiếu** → tự đề xuất mua phần thiếu (liên kết M3). |
| **BR-33** | Lệnh sản xuất phải cho phép **chỉ định người phụ trách** ở các công đoạn: **thợ cắt** (chọn trong 4 thợ), **thợ may** (ghi rõ người), **người phụ trách thêu/đính**. |
| **BR-34** | Đơn hàng có cột đánh dấu **yêu cầu đặc biệt** (VD `Thêu đính = Có`); đánh dấu này là dữ liệu đầu vào cho cảnh báo tự động ở M5 (`BR-37`). |

### Các trường dữ liệu bắt buộc của quy trình sản xuất

Trích nguyên vẹn từ mục 7 tài liệu gốc — **tất cả đều phải có trong hệ thống**:

**Nhóm thông tin đơn hàng**
| Trường | Kiểu |
|---|---|
| Ngày tạo đơn | Ngày |
| Mã đơn hàng | Text (tự sinh) |
| Trạng thái đơn | Chọn |
| Mã sản phẩm | Liên kết M1 |
| Hình ảnh sản phẩm | Ảnh |
| Màu sắc | Chọn |
| Size | Chọn |
| Số lượng | Số |
| Ghi chú (VD "có đính đá") | Text |
| Nhân viên sales | Liên kết người dùng |

**Nhóm mốc thời gian**
| Trường | Kiểu |
|---|---|
| Ngày trả khách | Ngày |
| Ngày xưởng hoàn trả sales | Ngày |
| Ngày gọi vải | Ngày |
| Ngày dự kiến vải về | Ngày |
| Ngày vải về thực tế | Ngày |
| Ngày gửi nguyên phụ liệu | Ngày |

**Nhóm xử lý & phân công**
| Trường | Kiểu |
|---|---|
| Trạng thái xử lý: **in / nhuộm / ép** | Chọn nhiều |
| Bàn giao thợ cắt (chỉ định 1 trong 4 thợ) | Liên kết người dùng |
| Thợ may (ghi rõ người thực hiện) | Liên kết người dùng |
| Công đoạn thêu/đính: trạng thái + người phụ trách | Chọn + Liên kết người dùng |

### Màn hình & thao tác

Bố cục màn hình chia 2 phần (theo ảnh mockup):

**Trái — Thông tin đơn hàng**: mã đơn, khách hàng, ngày đặt, ngày giao, trạng thái (badge `Đang sản xuất` / `Treo`), ảnh sản phẩm, ghi chú.

**Phải — Ma trận tiến độ (Flat UI)**:
```
┌────────────────────────────────────────────────────────────────────────────────────────┐
│ Tiến độ tổng đơn hàng   ███████████████████░░░░░░  65%                                  │
├───────┬──────┬──────┬────────────┬─────────────┬────────┬──────────────┬────────┬──────┤
│ Màu   │ Size │ SL   │ Cắt & Cấp  │ In/Thêu/Đính│  May   │ Ủi/Hoàn thiện│ Đóng gói│  %   │
├───────┼──────┼──────┼────────────┼─────────────┼────────┼──────────────┼────────┼──────┤
│ Đỏ    │  S   │  50  │ ✅ Hoàn    │ ✅ Hoàn     │ ✅ Hoàn│ ✅ Hoàn      │ ✅ Hoàn│ 100% │
│       │      │      │ 15/07 09:20│ 16/07 14:05 │ 18/07..│ 19/07 10:11  │ 20/07..│   💬 │
│ Đỏ    │  M   │ 120  │ ✅ Hoàn    │ ✅ Hoàn     │ 🔵 Đang│ ⚪ Chờ       │ ⚪ Chờ │  60% │
│ Đỏ    │  L   │ 100  │ ✅ Hoàn    │ 🟡 Treo     │ ⚪ Chờ │ ⚪ Chờ       │ ⚪ Chờ │  40% │
│ Trắng │  M   │  80  │ 🔵 Đang    │ ⚪ Chờ      │ ⚪ Chờ │ ⚪ Chờ       │ ⚪ Chờ │  10% │
└───────┴──────┴──────┴────────────┴─────────────┴────────┴──────────────┴────────┴──────┘
Click badge → đổi trạng thái + tự ghi ngày/giờ.  Icon 💬 → mở pop-up ghi chú.
```

- Dưới mỗi badge hiển thị **timestamp** ngay khi trạng thái ≠ `Chờ xử lý`.
- Hover badge hiển thị tooltip: người thao tác + lịch sử đổi trạng thái.
- Chú thích màu (legend) đặt dưới bảng.

### Tiêu chí nghiệm thu
- [ ] Đơn buôn 1 mã hàng × 2 màu × 3 size → ma trận sinh đúng 6 dòng.
- [ ] Click badge `Chờ xử lý` → thành `Đang xử lý`, timestamp hiện ngay dưới badge, không cần tải lại trang.
- [ ] Click tiếp → `Hoàn thành`, timestamp cập nhật, ghi vào nhật ký.
- [ ] Không tồn tại bất kỳ thao tác kéo thả nào trên toàn màn hình.
- [ ] Click icon comment → pop-up mở, gõ ghi chú, lưu, ô hiển thị dấu có ghi chú.
- [ ] Đơn chưa đủ NVL → trạng thái `Treo`, không bấm được công đoạn đầu tiên.
- [ ] Tài khoản chỉ có quyền bán lẻ → không thấy đơn bán buôn ở mọi màn hình.
- [ ] Đủ 100% các trường dữ liệu liệt kê ở bảng trên đều nhập & lưu được.

---

## M5 — Tự động hoá tiến trình (Event-driven Workflow)

### Mục tiêu
Biến các sự kiện đổi trạng thái thành hành động tự động, để không phụ thuộc vào việc con người nhớ báo cho nhau.

### Bảng luật tự động hoá

| Mã | Sự kiện (Trigger) | Điều kiện | Hành động tự động | Người nhận |
|---|---|---|---|---|
| **BR-35** | Công đoạn **"Cắt & Cấp vải"** chuyển sang `Hoàn thành` | Lệnh SX đang hoạt động | Sinh **"Phiếu xuất vải"** tương ứng lệnh SX và **trừ ngay tồn kho vải** tại thời điểm đó | Thủ kho, Kế toán (thông báo) |
| **BR-36** | **Bất kỳ** công đoạn chuyển sang `Hoàn thành` | Có công đoạn kế tiếp | Gửi **nhắc việc liên hoàn** tới bộ phận phụ trách công đoạn kế tiếp liền kề | Bộ phận công đoạn kế tiếp |
| **BR-37** | **Lưu lệnh sản xuất** | Cột yêu cầu đặc biệt `Thêu đính = Có` | Gửi **cảnh báo mua phụ liệu đặc thù ngay lúc lưu đơn** để bộ phận chủ động mua sớm | Người phụ trách thêu/đính |
| **BR-38** | Tồn kho vải xuống **âm** | — | Cảnh báo tồn kho âm | Thủ kho, Kế toán |
| **BR-39** | Đơn hàng còn `Treo` khi gần tới **ngày trả khách** | Còn ≤ N ngày (N cấu hình được) | Cảnh báo đơn có nguy cơ trễ hẹn | QL sản xuất, Sales phụ trách |

> **Ghi chú kỹ thuật:** phiếu xuất vải sinh tự động ở `BR-35` là phiếu **hệ thống tạo**, được đánh dấu rõ nguồn gốc `Tự động từ lệnh SX #...` để kế toán phân biệt với phiếu nhập tay.

### Màn hình & thao tác
Khu vực hiển thị 3 loại card thông báo (theo ảnh mockup), dùng màu phân biệt:
- 🟩 **Trừ kho tự động** — "Công đoạn Cắt & Cấp vải hoàn thành → đã sinh phiếu xuất vải và trừ tồn kho."
- 🟦 **Nhắc việc liên hoàn** — "Khâu May đã xong, bộ phận Ủi/Hoàn thiện tiếp nhận."
- 🟨 **Cảnh báo đặc thù** — "Đơn có đính đá — bộ phận thêu đính chuẩn bị mua phụ liệu."

Ngoài ra: **Trung tâm thông báo** (chuông ở thanh trên cùng) liệt kê toàn bộ cảnh báo chưa đọc, click vào nhảy thẳng tới đúng đơn/công đoạn.

### Tiêu chí nghiệm thu
- [ ] Bấm hoàn thành "Cắt & Cấp vải" → phiếu xuất vải được sinh, tồn kho vải giảm đúng lượng định mức, phiếu ghi rõ nguồn tự động.
- [ ] Bấm hoàn thành "May" → bộ phận Ủi/Hoàn thiện nhận được thông báo.
- [ ] Lưu đơn có tick "Thêu đính = Có" → người phụ trách thêu/đính nhận cảnh báo **ngay tại thời điểm lưu**, không đợi tới công đoạn thêu.
- [ ] Thông báo tồn tại cho tới khi người nhận đánh dấu đã đọc.

---

## M6 — Báo cáo & Phân tích (Reporting)

### Mục tiêu
Cho quản lý và giám đốc thấy: đơn đang tới đâu, khâu nào tắc, tiền trong kho bao nhiêu.

### Business rules

| Mã | Quy tắc |
|---|---|
| **BR-40** | **Công thức % tiến độ** = `Số lượng sản phẩm đã sản xuất ÷ Tổng số lượng yêu cầu của đơn`, đối chiếu với **ngày hẹn trả khách** để tô cảnh báo trễ. |
| **BR-41** | Báo cáo tiến độ **phân biệt rõ đơn bán lẻ và đơn bán buôn**, xem được riêng từng loại. |
| **BR-42** | Báo cáo hiển thị **trạng thái từng công đoạn** dưới dạng tỷ lệ % hoàn thành của công đoạn đó trên toàn bộ đơn đang chạy. |
| **BR-43** | **Phân tích điểm nghẽn (Bottleneck):** hệ thống tự nhận diện công đoạn đang gây ách tắc và **bôi đỏ** công đoạn đó. VD: Cắt & Cấp vải `100%` nhưng Thêu/Đính chỉ `20%` → bôi đỏ Thêu/Đính. **Cách xác định:** lấy công đoạn có **độ sụt lớn nhất so với công đoạn liền trước**, KHÔNG lấy công đoạn có % thấp nhất — vì theo bản chất dây chuyền, công đoạn sau không bao giờ vượt được công đoạn trước, nên công đoạn cuối luôn có % thấp nhất và chỉ tiêu "thấp nhất" là vô nghĩa. Với ví dụ trên: Cắt `100%` → Thêu `20%` cho độ sụt `80` điểm, lớn nhất chuỗi ⇒ Thêu/Đính là điểm nghẽn. |
| **BR-44** | **Báo cáo tài chính kho** (dành cho Giám đốc/Kế toán), dạng tiền tệ: **Tổng giá trị tiền nhập vải** · **Tổng giá trị xuất vải** · **Tổng giá trị vải đang tồn kho**. |
| **BR-45** | Báo cáo tài chính phải phản ánh cả phần **phiếu Treo** và **tồn âm**, tách bạch với số liệu hàng thực tế, để giám đốc thấy được chênh lệch dòng tiền vs hàng hoá. |

### Màn hình & thao tác
- **Biểu đồ tiến độ đơn hàng** — thanh progress theo từng đơn + biểu đồ tròn (donut) tổng thể: `Hoàn thành` / `Đang sản xuất` / `Chờ xử lý`.
- **Thanh phân tích điểm nghẽn** — danh sách công đoạn kèm thanh %, công đoạn thấp nhất tô **đỏ** kèm nhãn cảnh báo.
- **Bảng báo cáo tài chính kho** — 3 số lớn: Tổng tiền nhập vải · Tổng giá trị xuất · Tổng tồn kho.
- **Bộ lọc**: khoảng thời gian · loại đơn (lẻ/sỉ) · sản phẩm · nhân viên phụ trách.
- Xuất báo cáo ra Excel.

### Tiêu chí nghiệm thu
- [ ] Đơn 500 sp đã sản xuất 325 → hiển thị `65%`.
- [ ] Đơn quá ngày trả khách mà chưa 100% → được đánh dấu trễ hẹn.
- [ ] Cắt 100% / Thêu 20% → hệ thống chỉ đúng Thêu là điểm nghẽn và bôi đỏ.
- [ ] Số liệu tài chính khớp với tổng các phiếu nhập/xuất trong kỳ.
- [ ] Lọc riêng đơn bán lẻ ra kết quả khác với lọc đơn bán buôn.

---

## M7 — Trao đổi nội bộ (Internal Chat & Collaboration)

### Mục tiêu
Giữ toàn bộ trao đổi công việc trong hệ thống, gắn với đúng đơn hàng và công đoạn, chống trôi tin nhắn.

### Business rules

| Mã | Quy tắc |
|---|---|
| **BR-46** | Có **group chat chung**, **lưu lại toàn bộ lịch sử tin nhắn** trên phần mềm (không phụ thuộc ứng dụng bên ngoài). |
| **BR-47** | Mỗi **đơn hàng** có một khu vực trao đổi riêng; trong đó có thể trao đổi **theo từng công đoạn sản xuất**. |
| **BR-48** | Hỗ trợ **gõ `@tên`** (VD gõ `@Phương`) → hiện danh sách gợi ý → chọn → khi gửi, hệ thống **gửi thông báo nhắc việc trực tiếp** tới tài khoản người đó. |
| **BR-49** | Thông báo `@mention` tồn tại trong trung tâm thông báo cho tới khi người nhận xử lý — mục đích là **chống trôi tin nhắn và quên việc**. |
| **BR-49b** | Cho phép gửi kèm **hình ảnh / file** trong tin nhắn (ảnh mẫu, ảnh lỗi hàng). |

### Màn hình & thao tác
Bố cục 3 cột (theo ảnh mockup):
- **Trái**: danh sách kênh chat — kênh chung (`Chung`, `Sản xuất`, `Kho vải`, `Mua hàng`) và kênh theo đơn hàng (`DHB000234`, `DHB000233`, …).
- **Giữa**: khung tin nhắn, tên `@` được tô sáng, có ô nhập kèm nút đính kèm file và nút gửi.
- **Phải**: danh sách thành viên trong kênh.

### Tiêu chí nghiệm thu
- [ ] Gõ `@` hiện danh sách gợi ý người dùng, chọn được bằng bàn phím.
- [ ] Người được tag nhận thông báo và thấy dấu chưa đọc.
- [ ] Đóng trình duyệt mở lại, lịch sử tin nhắn còn nguyên.
- [ ] Mở đơn hàng → thấy đúng kênh chat của đơn đó.

---

## 4. Ngoài phạm vi (Out of Scope)

Khách hàng đã **nhấn mạnh loại bỏ** các hạng mục sau để tránh tốn chi phí và làm hệ thống dư thừa (mục 10 và mục 8 tài liệu gốc). Ghi rõ tại đây để chặn phát sinh về sau:

| # | Không làm | Nguồn |
|---|---|---|
| 1 | Theo dõi **chuyền may** | Mục 7, 10 |
| 2 | Bảng **kéo thả (Kanban Drag & Drop)** | Mục 8 phần tổng hợp |
| 3 | Quản lý **kỹ thuật, bảo trì máy móc** | Mục 10 |
| 4 | **Kho vải do khách hàng cấp** | Mục 10 |
| 5 | **Kho rập** | Mục 10 |
| 6 | Quản lý **nhà cung cấp vải** (khách tự xử lý) | Mục 6 |
| 7 | App mobile native (iOS/Android) | Suy ra từ phạm vi — cần khách xác nhận, xem mục 12 |

---

## 5. Luồng nghiệp vụ

### 5.1 Luồng chính: từ đơn hàng tới giao khách

```mermaid
flowchart TD
    A["Sales tạo đơn hàng"] --> B["Hệ thống trích định mức BOM theo mã hàng"]
    B --> C["Đối chiếu 3 cột: Tồn kho / Định mức / Đề xuất mua"]
    C --> D{"Nguyên phụ liệu đủ?"}
    D -- "Thiếu" --> E["Sinh Phiếu đề xuất mua hàng"]
    E --> F["Quản lý duyệt mua"]
    F --> G["Đơn hàng ở trạng thái TREO"]
    G --> H["Vải về, nhập kho, duyệt phiếu"]
    H --> D
    D -- "Đủ" --> I["Tạo Lệnh sản xuất + Lệnh xuất kho"]
    I --> J["Ma trận Flat UI: theo dõi theo Size × Màu"]
    J --> K["Cắt và Cấp vải"]
    K --> L["In / Thêu / Đính"]
    L --> M["May"]
    M --> N["Ủi / Hoàn thiện"]
    N --> O["Đóng gói"]
    O --> P["Nhập kho thành phẩm + sinh mã vạch"]
    P --> Q["Xưởng hoàn trả Sales — giao khách"]
```

### 5.2 Luồng nhập kho có phiếu Treo và xuất âm

```mermaid
flowchart TD
    A["Kế toán tạo phiếu nhập"] --> B{"Hàng đã về kho chưa?"}
    B -- "Chưa về — đã chi tiền" --> C["Phiếu trạng thái TREO"]
    C --> C1["Ghi nhận GIÁ TRỊ TIỀN vào báo cáo tài chính"]
    C1 --> C2["KHÔNG cộng vào tồn kho vật lý"]
    C2 --> D["Hàng về thực tế"]
    D --> E["Thủ kho duyệt phiếu — người duyệt khác người tạo"]
    B -- "Đã về" --> E
    E --> F["Cộng vào tồn kho vật lý"]
    G["Yêu cầu xuất vải cho lệnh sản xuất"] --> H{"Tồn kho đủ?"}
    H -- "Đủ" --> I["Xuất bình thường"]
    H -- "Không đủ" --> J["VẪN CHO XUẤT — tồn kho về số ÂM"]
    J --> K["Cảnh báo tồn kho âm cho Thủ kho và Kế toán"]
```

### 5.3 State machine — Trạng thái đơn hàng

```mermaid
stateDiagram-v2
    state "Nháp" as Nhap
    state "Treo — thiếu NVL" as Treo
    state "Chờ sản xuất" as ChoSanXuat
    state "Đang sản xuất" as DangSanXuat
    state "Hoàn thành" as HoanThanh
    state "Đã giao khách" as DaGiao
    state "Đã huỷ" as Huy

    [*] --> Nhap: Sales tạo đơn
    Nhap --> Treo: Thiếu nguyên phụ liệu
    Treo --> ChoSanXuat: Đã đủ NVL
    Nhap --> ChoSanXuat: Đủ NVL ngay từ đầu
    ChoSanXuat --> DangSanXuat: Tạo lệnh sản xuất
    DangSanXuat --> HoanThanh: Tất cả công đoạn xong
    HoanThanh --> DaGiao: Xưởng hoàn trả Sales
    DaGiao --> [*]
    Nhap --> Huy
    Treo --> Huy
    ChoSanXuat --> Huy
    Huy --> [*]
```

### 5.4 State machine — Trạng thái công đoạn (Click, không kéo thả)

```mermaid
stateDiagram-v2
    state "Chờ xử lý (xám)" as ChoXuLy
    state "Đang xử lý (xanh dương)" as DangXuLy
    state "Hoàn thành (xanh lá)" as HoanThanh
    state "Treo (vàng)" as Treo

    [*] --> ChoXuLy
    ChoXuLy --> DangXuLy: Click badge
    DangXuLy --> HoanThanh: Click badge
    ChoXuLy --> Treo: Menu — báo vướng mắc
    DangXuLy --> Treo: Menu — báo vướng mắc
    Treo --> DangXuLy: Menu — gỡ vướng
    HoanThanh --> [*]
    note right of HoanThanh
        Mỗi lần đổi trạng thái đều tự động
        ghi Timestamp + tên người thao tác
    end note
```

---

## 6. Data Model

### 6.1 Sơ đồ quan hệ (rút gọn phần lõi)

```mermaid
erDiagram
    products ||--o{ product_variants : "sinh mã con theo size"
    products ||--o{ boms : "định mức"
    boms ||--o{ bom_lines : "gồm"
    materials ||--o{ bom_lines : "vật tư"
    materials ||--o{ stock_balances : "tồn kho"
    warehouses ||--o{ stock_balances : "theo kho"
    stock_receipts ||--o{ stock_receipt_lines : "gồm"
    stock_issues ||--o{ stock_issue_lines : "gồm"
    orders ||--o{ order_lines : "gồm"
    product_variants ||--o{ order_lines : "được đặt"
    orders ||--o{ production_orders : "sinh lệnh SX"
    production_orders ||--o{ production_order_lines : "1 dòng = 1 màu × 1 size"
    production_order_lines ||--o{ production_tasks : "1 dòng = 1 công đoạn"
    production_tasks ||--o{ stage_status_logs : "nhật ký timestamp"
    production_tasks ||--o{ comments : "pop-up ghi chú"
    users ||--o{ production_tasks : "người phụ trách"
    purchase_requests ||--o{ purchase_request_lines : "gồm"
```

### 6.2 Bảng trung tâm — `production_tasks`

> **Đây là bảng quan trọng nhất của toàn hệ thống.** Một dòng = **một công đoạn của một tổ hợp (màu × size)**. Bảng này một mình chi phối 4 tính năng khác nhau, nên thiết kế sai ở đây sẽ kéo theo sai cả M4, M5 và M6.

| Cột | Kiểu | Ý nghĩa |
|---|---|---|
| `id` | PK | |
| `production_order_line_id` | FK | Trỏ tới dòng (màu × size) |
| `stage_code` | enum | `CAT_CAP_VAI` · `IN_THEU_DINH` · `MAY` · `UI_HOAN_THIEN` · `DONG_GOI` |
| `sequence` | int | Thứ tự công đoạn — dùng để tìm "công đoạn kế tiếp" cho `BR-36` |
| `status` | enum | `CHO_XU_LY` · `DANG_XU_LY` · `HOAN_THANH` · `TREO` |
| `assignee_id` | FK users | Người phụ trách (thợ cắt / thợ may / thêu đính) |
| `started_at` | datetime | Tự ghi khi chuyển sang `DANG_XU_LY` |
| `completed_at` | datetime | Tự ghi khi chuyển sang `HOAN_THANH` |
| `qty_done` | int | Số lượng đã làm xong — đầu vào công thức % của `BR-40` |

**Bảng này phục vụ đồng thời:**

| Dùng cho | Cách dùng |
|---|---|
| Ma trận Flat UI (`BR-24`, `BR-25`) | Pivot `production_order_line` × `stage_code` |
| Timestamp trên bảng (`BR-28`) | Đọc `started_at` / `completed_at` |
| Trigger trừ kho (`BR-35`) | Lắng nghe `status → HOAN_THANH` khi `stage_code = CAT_CAP_VAI` |
| Nhắc việc liên hoàn (`BR-36`) | Tìm task có `sequence + 1` cùng dòng |
| % tiến độ & bottleneck (`BR-40`, `BR-43`) | Gom nhóm theo `stage_code`, tính tỷ lệ `HOAN_THANH` |

### 6.3 Danh sách bảng theo nhóm

**Người dùng & phân quyền**
`users` · `roles` · `permissions` · `role_user` · `user_order_type_access` *(quyết định thấy đơn lẻ hay đơn sỉ — `BR-00b`)*

**Sản phẩm (M1)**
| Bảng | Cột chính |
|---|---|
| `products` | `base_code`, `name`, `short_name`, `price`, `image_path` |
| `product_variants` | `product_id`, `variant_code` (`A2401D-S`), `size`, `color`, `price`, `barcode` |
| `product_attachments` | `product_id`, `file_path`, `file_type` (`image`/`design`) |

**Kho (M2)**
| Bảng | Cột chính |
|---|---|
| `warehouses` | `code`, `name`, `type` (`VAI`/`PHU_LIEU`/`THANH_PHAM`) |
| `materials` | `code`, `name`, `unit`, `unit_price`, `image_path` |
| `stock_receipts` | `code`, `date`, `supplier_name`, `total_amount`, **`status`** (`NHAP`/`TREO`/`DA_DUYET`/`HUY`), `created_by`, `approved_by`, `approved_at` |
| `stock_receipt_lines` | `receipt_id`, `material_id`, `qty`, `unit_price`, `amount` |
| `stock_issues` | `code`, `date`, `type` (`SAN_XUAT`/`BAN`/`KHAC`), `production_order_id`, **`auto_generated`** *(đánh dấu phiếu sinh tự động — `BR-35`)* |
| `stock_issue_lines` | `issue_id`, `material_id`, `qty` |
| `stock_balances` | `warehouse_id`, `material_id`, **`qty_physical`**, **`qty_pending`** *(phần đang Treo)* — `qty_physical` **được phép âm** (`BR-13`) |

**Định mức & mua hàng (M3)**
| Bảng | Cột chính |
|---|---|
| `boms` | `product_id`, `color`, `version`, `is_active` |
| `bom_lines` | `bom_id`, `material_id`, `qty_per_unit`, `unit` |
| `purchase_requests` | `code`, `date`, `status` (`CHO_DUYET`/`DA_DUYET`/`TU_CHOI`), `created_by`, `approved_by` |
| `purchase_request_lines` | `request_id`, `material_id`, `qty_required`, `qty_in_stock`, `qty_to_buy` *(3 cột của `BR-18`)* |

**Đơn hàng & sản xuất (M4)**
| Bảng | Cột chính |
|---|---|
| `orders` | `code`, **`order_type`** (`BAN_LE`/`BAN_BUON`), `customer_name`, `sales_user_id`, `created_date`, **`due_date`** *(ngày trả khách)*, **`returned_to_sales_date`**, `status`, `note` |
| `order_lines` | `order_id`, `product_variant_id`, `color`, `size`, `qty` |
| `production_orders` | `code`, `order_id`, `status`, **`fabric_call_date`**, **`fabric_eta_date`**, **`fabric_actual_date`**, **`material_sent_date`**, **`process_type`** *(in/nhuộm/ép — chọn nhiều)*, **`has_embroidery`** *(cột tick `BR-34`)*, `cutter_user_id`, `sewer_user_id`, `embroidery_user_id` |
| `production_order_lines` | `production_order_id`, `color`, `size`, `qty` — **1 dòng = 1 dòng trong ma trận Flat UI** |
| `production_tasks` | *(xem 6.2)* |
| `stage_status_logs` | `task_id`, `from_status`, `to_status`, `changed_by`, `changed_at` — **chỉ ghi thêm, không sửa/xoá** (`BR-29`) |
| `comments` | `commentable_type`, `commentable_id`, `content`, `created_by`, `created_at` — dạng polymorphic để gắn vào **từng ô công đoạn** (`BR-30`) |

**Thông báo & chat (M5, M7)**
`notifications` (`user_id`, `type`, `title`, `body`, `link`, `read_at`) · `chat_rooms` (`type`: `CHUNG`/`DON_HANG`/`CONG_DOAN`, `order_id`) · `chat_messages` (`room_id`, `user_id`, `content`, `attachment_path`) · `message_mentions` (`message_id`, `mentioned_user_id`, `notified_at`)

---

## 7. Đặc tả UI/UX

### 7.1 Quyết định bố cục đã chốt

> **Sidebar trái cố định + trang "Tổng quan" gộp cả 7 module dạng lưới đúng như ảnh mockup khách cung cấp. Click item trên sidebar mở từng module ở dạng full màn hình với mức chi tiết cao hơn.**

Cách này thoả mãn cùng lúc hai yêu cầu: giữ đúng tinh thần **Flat UI** (`BR-23` — nhìn thấy toàn bộ hệ thống trên một màn hình, không click sâu) mà vẫn có chỗ để mỗi module hiển thị đủ chiều sâu nghiệp vụ.

### 7.2 Sidebar

| Icon | Menu |
|---|---|
| 🏠 | Tổng quan |
| 👕 | Sản phẩm |
| 📦 | Kho |
| 📐 | Định mức (BOM) |
| 🧾 | Đơn hàng |
| ⚙️ | Sản xuất |
| 🛒 | Mua hàng |
| 📊 | Báo cáo |
| 💬 | Trao đổi nội bộ |
| 🔧 | Cài đặt |

Chân sidebar hiển thị tài khoản đang đăng nhập + vai trò. Sidebar thu gọn được trên màn hình hẹp.

### 7.3 Hệ màu trạng thái (dùng thống nhất toàn hệ thống)

| Trạng thái | Màu | Áp dụng cho |
|---|---|---|
| `Hoàn thành` / `Đã duyệt` | 🟩 Xanh lá | Badge công đoạn, trạng thái phiếu |
| `Đang xử lý` | 🟦 Xanh dương | Badge công đoạn |
| `Chờ xử lý` | ⬜ Xám | Badge công đoạn |
| `Treo` / `Chưa nhập` | 🟨 Vàng | Badge công đoạn, **dòng phiếu nhập Treo** |
| Cảnh báo / Điểm nghẽn / Tồn âm | 🟥 Đỏ | Bottleneck, số tồn kho âm, đơn trễ hẹn |

### 7.4 Quy ước tương tác

| Hành vi | Quy ước |
|---|---|
| Đổi trạng thái | **Click trực tiếp vào badge** — không kéo thả, không mở modal xác nhận (thao tác phải nhanh) |
| Hiển thị timestamp | Dòng chữ nhỏ **ngay dưới badge**, định dạng `dd/MM HH:mm` |
| Xem lịch sử | **Hover** badge → tooltip hiện người thao tác + lịch sử đổi trạng thái |
| Ghi chú | **Icon 💬 ở góc ô** → click mở pop-up nhỏ neo tại ô đó (kiểu comment Excel); ô đã có ghi chú hiện chấm màu |
| Đặt trạng thái `Treo` | Click chuột phải vào badge hoặc menu `⋯` — tách khỏi luồng click chính để tránh bấm nhầm |

### 7.5 Responsive
Bố cục ưu tiên **desktop và tablet ngang** (thiết bị thực tế đặt tại xưởng). Trên màn hình hẹp: sidebar thu về dạng icon, lưới 7 module xếp thành 1 cột, **bảng ma trận tiến độ cuộn ngang** và **giữ cố định cột Màu/Size** khi cuộn.

### 7.6 Bản mockup HTML
Bản demo giao diện sẽ được dựng thành **một file HTML duy nhất** (HTML5 + Tailwind CSS qua CDN + FontAwesome qua CDN + Vanilla JS), có sẵn dữ liệu mẫu, mở bằng trình duyệt là xem được ngay — dùng để trình bày và chốt giao diện với khách **trước khi** bước vào lập trình thật.

*Bản mockup này chưa nằm trong phạm vi tài liệu PRD lần này, sẽ làm ở bước kế tiếp.*

---

## 8. Yêu cầu phi chức năng

| Nhóm | Yêu cầu |
|---|---|
| **Số người dùng** | 10–20 tài khoản, khoảng 10 người dùng đồng thời |
| **Hiệu năng** | Màn hình ma trận Flat UI tải trong **< 2 giây** với đơn có tới 50 dòng (màu × size). Đổi trạng thái phản hồi **< 300ms** (cập nhật tại chỗ, không tải lại trang) |
| **Tính sẵn sàng** | Giờ hành chính; chấp nhận bảo trì ngoài giờ |
| **Sao lưu** | Backup CSDL **tự động hằng ngày**, giữ tối thiểu 30 ngày |
| **Nhật ký (Audit)** | Bắt buộc ghi log cho: đổi trạng thái công đoạn, duyệt phiếu kho, sửa giá sản phẩm, sửa định mức. Log **chỉ ghi thêm**, không cho sửa/xoá |
| **Ngôn ngữ** | Tiếng Việt có dấu, mã hoá UTF-8 toàn hệ thống (giao diện, DB, file Excel xuất ra, tem in) |
| **Trình duyệt** | Chrome / Edge phiên bản mới; hoạt động tốt trên tablet ở xưởng |
| **File đính kèm** | Ảnh ≤ 5MB/file; file thiết kế (`.ai`, `.pdf`, `.psd`, `.cdr`) ≤ 50MB/file |
| **Bảo mật** | Đăng nhập bằng tài khoản/mật khẩu, mật khẩu mã hoá; phân quyền kiểm tra ở **tầng server**, không chỉ ẩn nút trên giao diện |
| **Thiết bị ngoại vi** | Máy in tem mã vạch và máy quét mã vạch — cần khách xác nhận model cụ thể, xem mục 12 |
| **Triển khai** | Ưu tiên **VPS cloud** (chi phí thấp, không cần IT tại chỗ). Phương án on-premise khả thi nhưng cần máy chủ và người vận hành — khách chọn |

---

## 9. Khuyến nghị công nghệ

### 9.1 Đề xuất chính

| Thành phần | Lựa chọn | Lý do |
|---|---|---|
| Backend + Admin | **Laravel + Filament** | Sinh nhanh phần CRUD, quy trình duyệt, phân quyền, import Excel — chiếm phần lớn khối lượng M1/M2/M3. Đây là cách rẻ nhất để hoàn thành các module "hành chính". |
| Màn hình M4 | **Trang custom riêng** (Livewire hoặc Vue) | Ma trận Flat UI là màn hình đặc thù, không dùng khuôn CRUD sinh sẵn được. Đây là nơi nên dồn công sức. |
| CSDL | **MySQL / MariaDB** | Phổ biến, hosting rẻ, dễ tìm người bảo trì tại Việt Nam |
| Realtime (chat + thông báo) | **WebSocket** (Laravel Reverb) hoặc polling | Nếu cần tiết kiệm, Phase 1 dùng polling cũng đủ dùng |
| Excel | Thư viện đọc/ghi Excel sẵn có | Phục vụ `BR-09`, `BR-17` |
| Mã vạch | Thư viện sinh barcode Code128 | Phục vụ `BR-06` |

**Lý do chọn hướng này:** ngân sách hạn chế → phải tối đa hoá phần code sinh tự động (CRUD/duyệt/phân quyền) để dành thời gian cho phần **thực sự khác biệt là M4**.

### 9.2 Phương án thay thế
**Next.js + PostgreSQL + Supabase** — giao diện linh hoạt và realtime tốt hơn, nhưng phải tự viết toàn bộ phần CRUD/phân quyền/duyệt, làm tăng khối lượng khoảng **15–20 man-day**. Chỉ nên chọn nếu khách muốn trải nghiệm giao diện cao cấp hơn và chấp nhận ngân sách lớn hơn.

### 9.3 So sánh "Viết mới" vs "Phần mềm có sẵn"

Đây là căn cứ cho quyết định ở ràng buộc **C4**.

| Tiêu chí | Phần mềm có sẵn (ERP đóng gói) | Viết mới theo yêu cầu |
|---|---|---|
| Chi phí ban đầu | Thấp hơn | Cao hơn |
| Chi phí dài hạn | Phí thuê bao theo tháng/người, tăng theo thời gian | Trả một lần + phí bảo trì |
| Thời gian triển khai | Nhanh (vài tuần) | 3–5 tháng |
| **Phiếu Treo + xuất âm** (`BR-11`, `BR-13`) | ❌ **Hầu hết đều chặn tồn kho âm** — đây là rào cản lớn nhất | ✅ Làm được chính xác |
| **Ma trận tiến độ theo size × màu** (`BR-24`) | ⚠️ Thường chỉ theo dõi ở cấp đơn, không tách size/màu | ✅ Làm được |
| **Cấm kéo thả, click đổi trạng thái + timestamp** (`BR-27`, `BR-28`) | ⚠️ Đa số thiết kế theo hướng Kanban kéo thả — ngược yêu cầu | ✅ Làm được |
| **Pop-up comment tại từng ô** (`BR-30`) | ❌ Hiếm có | ✅ Làm được |
| **Trừ kho tự động theo sự kiện công đoạn** (`BR-35`) | ⚠️ Có nhưng theo luồng cứng của phần mềm | ✅ Theo đúng luồng xưởng |
| Chỉnh sửa khi nghiệp vụ thay đổi | Phụ thuộc nhà cung cấp | Chủ động hoàn toàn |
| Rủi ro | Mua rồi phát hiện không đáp ứng 4 rule cốt lõi trên | Rủi ro vượt tiến độ / vượt ngân sách |

**Khuyến nghị:** bốn quy tắc **phiếu Treo · xuất âm · ma trận size × màu · cấm kéo thả** là những điểm phần mềm đóng gói khó đáp ứng nhất, mà lại đúng là những điểm khách nhấn mạnh nhất trong buổi họp. Nếu khách muốn thử hướng mua sẵn, nên **đưa 4 rule này ra làm tiêu chí loại** khi demo với nhà cung cấp — chỉ cần trượt 1 trong 4 thì phần mềm đó không dùng được cho xưởng.

---

## 10. Phân kỳ, Ước lượng & Ngân sách

### 10.1 Ước lượng khối lượng

| # | Hạng mục | Man-day |
|---|---|---|
| — | Nền tảng: khởi tạo dự án, đăng nhập, phân quyền, danh mục chung, triển khai | 9 |
| M1 | Quản lý sản phẩm + sinh mã con + mã vạch + in tem | 7 |
| M2 | Quản lý kho 3 loại + import Excel + duyệt + **phiếu Treo** + **xuất âm** | 14 |
| M3 | Định mức BOM + đối chiếu 3 cột + phiếu đề xuất mua | 9 |
| M4 | **Đơn hàng + Lệnh sản xuất + ma trận Flat UI + comment + timestamp** | 18 |
| M5 | Tự động hoá: trừ kho, nhắc việc liên hoàn, cảnh báo đặc thù | 7 |
| M6 | Báo cáo tiến độ + bottleneck + tài chính kho | 9 |
| M7 | Chat nội bộ + `@mention` + thông báo | 7 |
| — | Kiểm thử, UAT, đào tạo người dùng, tài liệu hướng dẫn | 9 |
| | **TỔNG** | **89** |

*Đơn vị: man-day (1 người làm 1 ngày). Chưa gồm chi phí hosting, tên miền, máy in tem, máy quét.*

### 10.2 Phân kỳ đề xuất

| Phase | Nội dung | Man-day |
|---|---|---|
| **Phase 1 — MVP chạy được thật** | Nền tảng · M1 · M2 *(kho vải + Treo + xuất âm)* · M3 · **M4 đầy đủ** · phần lõi M5 *(trừ kho tự động)* · test & đào tạo | **62** |
| **Phase 2 — Hoàn thiện** | M2 *(kho phụ liệu + kho thành phẩm + máy quét)* · M5 phần còn lại · **M6** · **M7** · test bổ sung | **27** |

**Lý do chia như vậy:** Phase 1 giữ trọn 4 quy tắc cốt lõi khiến khách phải viết mới (Treo · xuất âm · ma trận size×màu · click đổi trạng thái). Hết Phase 1 là xưởng đã dùng được vào việc thật. M6 và M7 là phần *nhìn lại* và *trao đổi* — hoãn được mà không chặn sản xuất.

### 10.3 Đối chiếu với ngân sách — cần khách quyết

Tài liệu ghi ngân sách *"khoảng vài chục triệu VNĐ"*. Quy đổi theo các mức đơn giá phổ biến:

| Đơn giá / man-day | Phase 1 (62 MD) | Toàn bộ (89 MD) |
|---|---|---|
| 600.000 đ | ~37 triệu | ~53 triệu |
| 800.000 đ | ~50 triệu | ~71 triệu |
| 1.000.000 đ | ~62 triệu | ~89 triệu |

**Nhận định thẳng thắn:**
- **Làm trọn gói cả 7 module trong "vài chục triệu" là không khả thi** ở hầu hết mức đơn giá. Cần nói rõ điều này với khách ngay từ đầu thay vì để vỡ ngân sách giữa chừng.
- **Phase 1 thì khả thi** nếu ngân sách ở khoảng **40–60 triệu**. Đây là phương án đề xuất.
- Ba hướng để khách chọn:
  1. **Làm Phase 1 trước, Phase 2 sau** khi thấy hiệu quả *(đề xuất)*.
  2. **Tăng ngân sách** lên khoảng 70–90 triệu để làm trọn gói.
  3. **Thử hướng phần mềm có sẵn** — nhưng phải kiểm tra 4 rule ở mục 9.3 trước khi mua.

> Việc thu hẹp phạm vi là **quyết định của khách hàng**, không phải của đơn vị phát triển. PRD này cố tình đặc tả **đầy đủ cả 7 module** để khách có bức tranh toàn cảnh trước khi cắt.

---

## 11. Ma trận truy vết yêu cầu (Traceability)

### 11.1 Đối chiếu 11 mục nhu cầu gốc

| Mục tài liệu gốc | Nội dung | Đáp ứng tại |
|---|---|---|
| 1 | Quản lý sản phẩm may, đính kèm ảnh/file thiết kế | **M1** — `BR-01`, `BR-05` |
| 2 | Kho vải: bulk import, đính kèm ảnh | **M2** — `BR-08`, `BR-09` |
| 3 | Kho phụ liệu: nhập–xuất, quy trình xác nhận | **M2** — `BR-07`, `BR-12` |
| 4 | Kho thành phẩm: import Excel, cột ảnh, tự tạo mã, sinh mã vạch, tích hợp máy quét | **M2** — `BR-15`; **M1** — `BR-06b` |
| 5 | Định mức: upload file mẫu, thiết lập định mức | **M3** — `BR-16`, `BR-17` |
| 6 | Đơn hàng: đề xuất vải theo định mức, so tồn kho, đủ/thiếu, tự đề xuất mua, đơn "Treo", tạo lệnh xuất kho; không quản lý NCC | **M4** — `BR-31`, `BR-32`; **M3** — `BR-18`–`BR-21`; ràng buộc **C1** |
| 7 | Lệnh sản xuất: không theo dõi chuyền, nhiều trạng thái, ghi thời gian, cảnh báo công đoạn kế, một màn hình tổng quan, theo dõi theo size/màu, phân quyền lẻ/sỉ, cảnh báo đính đá; **đầy đủ danh sách trường** | **M4** — `BR-22`–`BR-34` + bảng trường bắt buộc; **M5** — `BR-36`, `BR-37`; **§2.3** `BR-00b`; ràng buộc **C2** |
| 8 | Báo cáo: tiến độ theo %, phân biệt lẻ/sỉ, trạng thái công đoạn; dòng tiền, chi phí vải, xuất–nhập–tồn, xuất âm & Treo | **M6** — `BR-40`–`BR-45` |
| 9 | Trao đổi nội bộ: chat nhóm, trao đổi theo công đoạn | **M7** — `BR-46`, `BR-47` |
| 10 | Các mục không cần | **§4** Out of Scope, dòng 1, 3, 4, 5 |
| 11 | Ngân sách vài chục triệu; cân nhắc viết mới vs mua sẵn | **§10.3** và **§9.3** |

### 11.2 Đối chiếu 8 mục phần "Tổng hợp từ meeting"

| Mục | Nội dung trọng yếu | Đáp ứng tại |
|---|---|---|
| 1 | Logic sinh mã con theo dải size dùng chung ảnh/giá; tem in **4 trường bắt buộc** | **M1** — `BR-02`, `BR-03`, `BR-06` |
| 2 | Kho: duyệt (người nhập ≠ người duyệt); **phiếu Treo**; **xuất âm** | **M2** — `BR-10`–`BR-14`; **§2.3** `BR-00a` |
| 3 | **Đối chiếu 3 cột**; cho nhập `0`; sinh phiếu đề xuất mua | **M3** — `BR-18`, `BR-19`, `BR-20` |
| 4 | Tách UI lẻ/sỉ; **Flat UI**; theo dõi size/màu; **cấm kéo thả** + click đổi trạng thái + timestamp; **pop-up comment**; đơn Treo | **M4** — `BR-22`–`BR-31` |
| 5 | Trừ kho tự động; nhắc việc liên hoàn; cảnh báo mua phụ liệu đặc thù | **M5** — `BR-35`, `BR-36`, `BR-37` |
| 6 | Công thức % tiến độ; **phân tích điểm nghẽn bôi đỏ**; báo cáo tài chính kho | **M6** — `BR-40`, `BR-43`, `BR-44` |
| 7 | Group chat lưu lịch sử; trao đổi theo công đoạn; **`@tên` nhắc việc** | **M7** — `BR-46`–`BR-49` |
| 8 | Out of scope | **§4** |

**Kết luận truy vết:** không có mục nào của tài liệu gốc bị bỏ sót.

---

## 12. Câu hỏi mở — cần khách hàng xác nhận trước khi lập trình

> Đây là những điểm tài liệu gốc chưa nói rõ. **Không suy đoán** — cần chốt với khách để tránh làm lại.

| # | Câu hỏi | Vì sao quan trọng | Giả định tạm |
|---|---|---|---|
| 1 | **Dải size chính xác** gồm những mã nào? Tài liệu ghi "XS đến 3XL" nhưng ảnh mockup chỉ thấy tới XXL. | Quyết định số mã con sinh ra cho mỗi sản phẩm (`BR-02`) | Tạm dùng 7 size: `XS, S, M, L, XL, XXL, 3XL` |
| 2 | **Mã con có gắn màu không?** VD `A2401D-S` hay `A2401D-DO-S`? | Ảnh hưởng cấu trúc mã, tem in và số lượng bản ghi | Tạm: mã con chỉ theo size; màu quản lý ở cấp đơn hàng |
| 3 | **Ai có quyền duyệt** phiếu đề xuất mua hàng — Giám đốc hay Quản lý sản xuất? | Quyết định luồng duyệt (`BR-20`, `BR-21`) | Tạm: Giám đốc |
| 4 | **Kênh gửi cảnh báo**: chỉ trong phần mềm, hay cần thêm Zalo / email / SMS? | Zalo OA làm tăng đáng kể chi phí và thời gian | Tạm: chỉ thông báo trong phần mềm |
| 5 | **Đơn vị tính vải** là mét, kg, hay cây? Có cần quy đổi giữa các đơn vị? | Ảnh hưởng công thức định mức và tồn kho | Tạm: mét (m) |
| 6 | **Xử lý hàng lỗi / tái chế / hao hụt** như thế nào? Tài liệu chưa nhắc tới. | Nếu cần thì phải bổ sung luồng và trường dữ liệu, tăng khối lượng | Tạm: chưa đưa vào phạm vi |
| 7 | **Đơn hàng bị huỷ giữa chừng** thì xử lý số vải đã xuất ra sao? | Ảnh hưởng tồn kho và báo cáo tài chính | Tạm: cho nhập trả lại kho bằng phiếu thủ công |
| 8 | **Model máy in tem và máy quét mã vạch** khách đang dùng hoặc dự định mua? | Quyết định khổ tem, cách kết nối (`BR-06`) | Tạm: máy in tem khổ chuẩn + máy quét kiểu bàn phím |
| 9 | Có cần **app mobile** cho thợ bấm trạng thái ngay tại xưởng không, hay dùng tablet mở web là đủ? | Làm app native sẽ tăng khối lượng rất nhiều | Tạm: web responsive trên tablet |
| 10 | Có cần **chuyển dữ liệu cũ** từ Excel hiện tại sang hệ thống mới không? Khối lượng bao nhiêu? | Là một hạng mục công việc riêng chưa tính trong ước lượng | Tạm: chưa tính vào 89 man-day |
| 11 | **Số lượng màu** của một mã hàng thường tối đa bao nhiêu? | Quyết định giới hạn số dòng của ma trận Flat UI, ảnh hưởng hiệu năng | Tạm: ≤ 10 màu × 7 size = 70 dòng |
| 12 | Ngoài **thêu/đính đá**, còn yêu cầu đặc biệt nào khác cần cảnh báo sớm không? | Quyết định cột đánh dấu là 1 ô tick hay danh sách (`BR-34`) | Tạm: chỉ 1 cột "Thêu đính" |

---

## 13. Bước tiếp theo

| # | Việc | Người chịu trách nhiệm |
|---|---|---|
| 1 | Khách hàng đọc PRD và trả lời **12 câu hỏi mở** ở mục 12 | Khách hàng |
| 2 | Chốt **phương án phân kỳ và ngân sách** theo mục 10.3 | Khách hàng |
| 3 | Dựng **file HTML mockup** theo đặc tả mục 7 để khách duyệt giao diện | Đơn vị phát triển |
| 4 | Cập nhật PRD lên **v1.1** sau khi có câu trả lời, ký xác nhận phạm vi | Hai bên |
| 5 | Lập kế hoạch chi tiết theo sprint và bắt đầu Phase 1 | Đơn vị phát triển |

---

*Hết tài liệu — PRD v1.0*
