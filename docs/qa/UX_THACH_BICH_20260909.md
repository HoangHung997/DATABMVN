# H2 Ver2 — UX QA với bộ hồ sơ Thạch Bích, 09/09/2026

## Kết luận và phạm vi

**CHƯA ĐẠT NGHIỆM THU. Không tuyên bố đã trải nghiệm/kiểm thử hết mọi chức năng.**

- Baseline ứng dụng: `ef87c150901d828fe0cf6950d6d09d4d53894fb5`.
- Nera submodule: `f890ae2610e0e08175e45ea1b0d8bb7650a24754`.
- Nhánh QA: `qa/ux-thach-bich-20260909`. Không sửa source sản phẩm, không sửa/merge vào `main`.
- CI baseline: https://github.com/HoangHung997/DATABMVN/actions/runs/34300873413
- CI xuất executable dùng cho audit: https://github.com/HoangHung997/DATABMVN/actions/runs/34301017135
- Đã chạy và thao tác GUI thực tế trên executable Linux self-contained trong Xvfb/Openbox 1600×1000. Linux chỉ là nền tảng kiểm thử bổ sung, không thay nghiệm thu bản Windows/macOS theo README.
- Windows đã build/test tự động trên GitHub Actions; chưa thao tác desktop Windows có Microsoft Word. Mở Word trên Linux dùng LibreOffice Writer theo file association, không phải Microsoft Word.

Đã dùng bản sao đúng ba file người dùng gửi: `Excel_CV_ThachBich.dlda`, `2. ho so khao sat.docx`, `3. PA thi công RPBMVN .doc`. SHA-256 ba bản gốc cuối phiên không đổi. Không thẩm định nội dung chuyên ngành/pháp lý của hồ sơ.

**UPLOAD CHƯA HOÀN THÀNH:** ba file binary gốc chưa được tải lên repository. Workflow, báo cáo và manifest không thay cho fixture binary. Công cụ GitHub dùng trong phiên nhận văn bản/base64, không có thao tác tải trực tiếp file cục bộ; đường đẩy binary chưa hoàn tất. Bộ fixture nguyên bản, báo cáo HTML, bảng coverage 82 mục và bằng chứng được bàn giao qua tệp đính kèm cuộc trò chuyện. Không coi thư mục fixture dự kiến trong manifest là file đã tồn tại trên GitHub.

## Kết quả thực thi

| Hạng mục | Kết quả | Giới hạn |
|---|---|---|
| Release build Windows/Linux | Cả hai thành công | Không đồng nghĩa các chức năng đạt |
| Bộ test hiện có, mỗi OS | 151 đạt / 1 lỗi / 152 tổng | Đây là unit/integration test, không phải 152 thao tác UX |
| Đọc DLDA bằng engine của dự án | 6 sheet, 401 dòng logic | File có khoảng một triệu phần tử ô XML, phần lớn trống |
| Mở DLDA bằng GUI | Mở được bản sao qua hộp thoại | Linux supplemental GUI |
| F2 sửa văn bản và liên sheet | Marker TTC phản ánh sang Main/HSHC | Chỉ ca đã thử |
| Nhập `13,95` và lưu | **1395 ở ô nguồn và ô phụ thuộc** | Lỗi chứng minh bằng GUI+XML; test cùng lỗi trên Windows/Linux |
| Lưu trong chuỗi chèn hàng/lọc | **Saving kéo dài hơn 11 phút** | Một chuỗi trên Linux; chưa cô lập nguyên nhân hay tái hiện native Windows |
| DOCX qua verifier của app | 88/90 MERGEFIELD cập nhật | 2 lượt thiếu khóa `Date_BGMB_KS` |
| Format Word | 6/6 ca đạt | Không bao phủ mọi chuỗi định dạng |
| DOC legacy / Word GUI end-to-end | Bị chặn hoặc chưa nghiệm thu | Cần Microsoft Word/H2 Word Bridge/COM phù hợp |
| Bảo toàn vòng lưu GUI đơn giản | 1248 công thức hữu hiệu, 29 rule duplicateValues còn đủ | Không chứng minh mọi cached value đúng hoặc vòng lưu cấu trúc đạt |

Các nhóm test: AppServices 22; Core 52; Documents 20; WindowsServices 3; Desktop 54 đạt + 1 lỗi. WindowsServices test xanh không phải bằng chứng Word COM thực tế đã chạy. Workflow vẫn đỏ vì lỗi test, dù đã xuất executable có nhãn audit-only để điều tra.

## UX-P1-01 — Dấu phẩy thập phân bị bỏ và lưu sai dữ liệu

**Ưu tiên: chặn nghiệm thu tính đúng dữ liệu. Đã tái hiện.**

Các bước GUI trên bản sao:

1. Mở DLDA, Document → TTC!C3. Ô tên dự án được dùng tạm để thử đường nhập liệu chung, không sửa dữ liệu sản xuất.
2. F2 → chọn hết → nhập `13,95` → Enter.
3. Về Main: HSHC hiển thị `1395`.
4. Ctrl+S, kiểm tra XML của bản lưu.

Thực tế: TTC!C3 có `<v>1395</v>`; HSHC!B3, HSPAKTTC!B3, HSGS!B3 vẫn giữ công thức VLOOKUP nhưng cached value là 1395. Đây không chỉ là hiển thị sai.

Kỳ vọng: nếu parse số theo quy ước nhập Việt Nam, giá trị số phải là 13.95; nếu giữ văn bản thì phải giữ `13,95`. Không được âm thầm đổi thành 1395.

Test có sẵn cùng thất bại trên Windows/Linux: `NativeGrid_EditRecalculatesCrossSheetAndTransitiveFormulaCachesInPlace`, `tests/H2.Desktop.Tests/MainViewModelStartupTests.cs:676`, expected `13.95`, actual `1395`.

Bằng chứng trong gói bàn giao: `screens/45-number-comma-document.png`, `screens/46-number-comma-main.png`, `numeric-comma-xml.json`, `numeric-comma-repro.dlda`, TRX hai OS. File repro cố ý thay nội dung, không dùng làm hồ sơ sản xuất.

Đề nghị sửa thống nhất culture ở nhập/lưu/tính lại/hiển thị. Tái kiểm số âm, dấu phân nhóm, `13,95`, `13.95`, `1.234,56`, `1,234.56`, ô Text và chuỗi mơ hồ; kiểm tra nguồn, tham chiếu trực tiếp, VLOOKUP, mở lại file. Không đổi expected thành 1395 để làm test xanh.

## UX-PERF-02 — Lưu không hoàn tất trong cửa sổ quan sát

Sau chuỗi copy/format, chèn hàng trước TTC hàng 3, Ctrl+S, mở/áp dụng filter, lưới đã có hàng trống (C3 chuyển C4) nhưng vẫn hiển thị `Saving workbook: Excel_CV_ThachBich.dlda`.

Last-write của file: 02:15:11 UTC. Ảnh/trạng thái cuối: 02:26:42 UTC vẫn Saving, hơn 11 phút sau. RSS khoảng 1.24 GiB; mẫu CPU 5 giây sau đó khoảng 100% một lõi. Đã dừng chủ động tiến trình QA chỉ dùng bản sao; không phải bằng chứng app tự crash.

Không đánh dấu vòng chèn hàng/lưu là đạt. Chưa cô lập lỗi thuộc chèn hàng, recalc, filter hay ghi file, chưa tái hiện trên Windows/macOS chính thức. Không kết luận deadlock, không kết luận file gốc hỏng. Cần chạy lại từng thao tác độc lập với profiler, phân tách thời gian xử lý và xác nhận save/reopen.

DLDA chứa nhiều ô XML trống là dữ liệu kiểm thử hiệu năng hữu ích; chưa chứng minh đó là nguyên nhân trực tiếp của Saving kéo dài. Bằng chứng: `screens/69-final-saving-state.png`, `final-runtime-status.json`, `actions.jsonl`.

## Kiểm tra tránh báo lỗi nhầm

### DLDA

Reader đọc HSHC, HSPAKTTC, HSGS, TTC, DL, TTCDTNT. Batch read đầu 1984.8 ms; warm batch trung bình ba lần 1033.6 ms. Đây là thời gian engine trong môi trường thử, không phải cam kết thời gian mở GUI/NAS.

File gốc có sẵn 30 cached error `#N/A`/`#VALUE!`, không gán chúng cho app. Reader không để lại `_x000A_`/`_x000D_` chưa giải mã trong các giá trị kiểm tra.

Trong bản GUI lưu đơn giản, 1248/1248 công thức hữu hiệu và 29/29 rule duplicateValues được giữ; đã quy đổi shared formula để so sánh ngữ nghĩa. Không coi thay đổi shared → explicit là mất công thức. `styles.xml` được giữ nguyên. Điều này không xóa bỏ lỗi giá trị 1395 và không bao phủ vòng save cấu trúc đang dở.

### Guard định dạng của verifier

Lần đầu báo `Workbook cell formats changed during edit/save round trip`. Đối chiếu XML độc lập: không thay style IDs/styles.xml, công thức và 29 rule còn đủ; ô HSHC!B2 trống chuyển thành inlineStr rỗng, số formatted cells reader đếm từ 377 lên 378.

Lần thứ hai trên bản roundtrip đó, riêng workbook edit/save đạt, bảo toàn 295 công thức HSHC và 378 formatted cells. Exit code toàn lần hai vẫn 1 vì không cung cấp file Word cho lần thử cô lập này, không phải workbook tiếp tục hỏng.

Kết luận: cần rà guard/chữ ký định dạng và biểu diễn ô trống; chưa có bằng chứng phá font/màu/viền. Không gán cảnh báo này thành lỗi mất định dạng đã xác nhận.

### DOCX khảo sát

Verifier đọc 90 lượt MERGEFIELD, chọn HSPAKTTC khớp nhất, cập nhật 88; 2 lượt thiếu `Date_BGMB_KS`. Không tự lấy ngày bàn giao thi công hoặc điền ngày giả thay dữ liệu khảo sát.

Output ZIP hợp lệ, còn 38 part, 26 bảng, 8 section, 90 MERGEFIELD. Sáu ca format VN/EN/số VN phần lẻ/ngày/UPPER/RUTGON0 kết hợp định dạng số đạt. Chưa nghiệm thu phân trang, header/footer, căn dòng và layout in trong Microsoft Word. Không dùng khác biệt phân trang LibreOffice để kết luận app làm lệch trang.

### DOC phương án thi công

Đây là OLE DOC thật. Legacy verifier báo `PlatformNotSupportedException: Legacy .doc verification requires Windows Word COM`. Mở được bằng app mặc định không chứng minh cập nhật DOC qua COM đã đạt.

## Đánh giá UX và phạm vi chức năng

**Điểm đã thấy hoạt động:** bố cục Document Home gọn; thu gọn/mở rộng ribbon giải phóng chiều cao; sửa văn bản phản ánh liên sheet; Ghim; UpdateVerNew mở dialog, thêm/lưu/xóa/xuất/nhập ánh xạ thử được xác nhận qua JSON; mở dialog filter. Nên giữ các phần này khi sửa.

**Các điểm gây khó:**

- Main: cột tên field quá hẹp, nhiều khóa chỉ còn `TenDu`/`Phaply`. Đề nghị min-width hợp lý cho Main, resize/tooltip và chỉ rõ ô sắp chèn; không cần dựng spreadsheet khác quanh Nera.
- Trạng thái: sau sửa TTC có thể báo ô phụ thuộc HSGS; `No document updated yet` đứng cạnh hoạt động lưu workbook. Tách trạng thái DLDA chưa lưu/đang lưu/đã lưu khỏi Word kết nối/cập nhật/kết quả; không để sự kiện ô phụ thuộc ghi đè mất nguồn thao tác.
- Word: thiếu chỉ dẫn kết nối tại chỗ. List Field/Show-Hide báo yêu cầu H2 Word add-in sau khi bấm; nên có trạng thái sẵn sàng và hướng dẫn ngay cạnh nhóm Word.
- Nhãn `Update`, `UpdateVerNew`, `List Docx`, `>>>` chưa diễn đạt công việc, trộn ngôn ngữ. Đề nghị nhãn rõ như Cập nhật dữ liệu vào Word, Chuyển đổi tên field, Tài liệu Word.

**Không báo nhầm:** Main và Document nhớ sheet/view riêng trong cùng workbook là chủ đích được mã `RestoreMainSheetAfterDocument` thể hiện. Main ở HSHC và Document ở TTC tự nó không phải bug.

| Nhóm chức năng | Tình trạng chi tiết |
|---|---|
| Khởi động, mở DLDA, đọc sheet | Đã chạy; phục hồi toàn bộ view của cả 6 sheet chưa nghiệm thu |
| F2, sửa văn bản/liên sheet, Ctrl+S đơn giản | Có kết quả; decimal-comma không đạt |
| Home thu/mở, Ghim | Đã xác nhận trong GUI Linux |
| Copy/paste nội bộ | Quan sát được dữ liệu đích; chưa bao phủ nhiều ô/format/ứng dụng ngoài |
| Undo/redo, cắt/dán, tìm cột B | Đã thử một phần; cần ca độc lập do độ trễ/focus |
| Bold/Italic/Underline/Percent/Center | Đã bấm; chưa xác nhận riêng sau lưu/mở lại |
| Font/size/fill/font-color/border/wrap/merge và số format khác | Chưa nghiệm thu đầy đủ từng control |
| Chèn hàng | Thấy hàng mới; save tiếp theo không hoàn tất trong phiên quan sát |
| Xóa/ẩn/hiện hàng, chèn/xóa/ẩn/hiện cột | Chưa thử đủ |
| Dialog filter | Mở được; apply/clear/kết hợp tìm B cần thử lại |
| Chọn DOC/DOCX, mở qua file association | Có kết quả trên Linux; không phải MS Word |
| Update, Show/Hide, chèn field, Section, màu field | Bị chặn hoặc chưa nghiệm thu do Word/Bridge/COM |
| List Field reload/select/navigate/edit/save/sync | Bị chặn hoặc chưa nghiệm thu Word live |
| UpdateVerNew mapping CRUD/import/export | Đạt trên profile QA; áp dụng lên Word còn bị chặn; validation còn thiếu |
| Engine DOCX / format | 88/90 field; 6 format đạt; thiếu Date_BGMB_KS |
| Engine DOC legacy | Chưa chạy trên Windows Word COM |
| Resize/DPI/zoom, NAS/offline, khóa/xung đột, đóng/phục hồi, macOS | Chưa thử đầy đủ |
| Upload ba binary fixture | Chưa hoàn thành |

Bảng 82 mục trong gói bàn giao bao gồm chức năng, nền tảng và bàn giao, không phải 82 chức năng đạt. Mỗi mục ghi phương pháp, bằng chứng, giới hạn.

Ảnh 35–39 bị ảnh hưởng vị trí cửa sổ/focus, không dùng để đánh dấu pass. Ảnh 62–63 không chứng minh insert/save hoàn tất; tên ảnh là thao tác yêu cầu, không phải verdict. Ảnh 69 là trạng thái cuối vẫn Saving. Nhật ký ghi rõ dừng chủ động tiến trình thử.

## Điều kiện tiếp tục nghiệm thu

1. Sửa đúng lỗi số, chạy lại test và chứng minh giá trị nguồn/phụ thuộc/lưu/mở lại.
2. Tái hiện độc lập chuỗi cấu trúc/lưu trên Windows với bộ DLDA nguyên bản, profiler và XML diff.
3. Kết nối Windows có Microsoft Word/H2 Word Bridge, hoàn thành DOC và DOCX end-to-end; giải quyết khóa khảo sát bằng dữ liệu đúng.
4. Hoàn tất các control/ribbon/clipboard/filter/lifecycle còn thiếu, rồi cải thiện cột field, nhãn lệnh, trạng thái lưu/kết nối.

**Khuyến nghị QA:** chưa nghiệm thu để chỉnh sửa hồ sơ thật. Kết quả có lỗi đã chứng minh, giới hạn kiểm thử được ghi rõ; ba file gốc còn nguyên vẹn.
