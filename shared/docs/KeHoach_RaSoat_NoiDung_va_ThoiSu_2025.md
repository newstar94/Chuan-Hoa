# KẾ HOẠCH TRIỂN KHAI: NHÓM "RÀ SOÁT NỘI DUNG" VÀ "TÍNH THỜI SỰ 2025"

> **Tài liệu tham chiếu dự án**: `ChuanHoa.Client.Core`, `ChuanHoa.AddIn.Vsto`, `shared/rules/canonical`
> **Trạng thái**: Đợt 1, 2 và 3a đã triển khai (13 rule, bản 1.0.0.203); Đợt 3b chưa làm. Xem Mục 8.
> **Mục tiêu**: Bổ sung vào lệnh **"Kiểm tra thể thức"** hai nhóm kiểm tra mà sản phẩm hiện chưa có:
> 1. **Rà soát nội dung** (`CONTENT-*`): lỗi ngày tháng, viện dẫn, nơi nhận, số liệu trong bảng — những lỗi người đọc dễ bỏ sót và không thuộc thể thức.
> 2. **Tính thời sự 2025** (`CURRENCY-*`): văn bản ban hành sau sắp xếp đơn vị hành chính và bộ máy năm 2025 nhưng còn nhắc cấp huyện, tỉnh cũ, cơ quan đã giải thể hoặc văn bản đã hết hiệu lực.

## 0. NGUYÊN TẮC BẤT BIẾN

1. **Chỉ báo, không sửa.** Mọi rule trong kế hoạch có `fixPolicy = ReportOnly`. 1-Click không được đổi chữ hay số liệu vì một finding `CONTENT-*`/`CURRENCY-*`. Tự sửa (nếu có) là giai đoạn riêng, cần quyết định riêng (Mục 5, DEC-038).
2. **Thà bỏ sót còn hơn báo nhầm.** Mỗi rule có điều kiện kích hoạt hẹp; khi thiếu dữ kiện (không đọc được ngày ban hành, bảng có ô gộp, số viết mơ hồ) thì **không báo** và ghi rule vào `NotEvaluatedRuleCodes`. Cổng chất lượng là **0 báo nhầm** trên corpus sạch (Mục 4.3).
3. **Tại máy, theo quy tắc.** Tuân thủ DEC-024 (không gửi nội dung tài liệu) và ADR-016 (không AI, không model). Dữ liệu tham chiếu đi kèm gói quy tắc có chữ ký.
4. **Fail closed như AcademicTypography.** Nhóm mới là một profile typed trong `chuanhoa.local-rule-pack.v2`, **mặc định tắt**, chỉ bật bằng payload có chữ ký; mã lạ hoặc mục `autoFix` trong profile làm hỏng gói (ADR-009).
5. **Comment theo ADR-013.** Thân comment chỉ có `Hiện tại:` và `Yêu cầu đúng:`; neo chính xác; không ghi mã rule hay căn cứ trong thân comment.
6. **Dữ liệu tự xây từ nguồn chính thức.** Danh mục cơ quan đã sắp xếp và tình trạng hiệu lực văn bản được lập từ Công báo/văn bản gốc, có số hiệu và ngày hiệu lực cho từng mục. Không lấy danh sách hay mã của sản phẩm bên thứ ba.

## 1. PHẠM VI

### 1.1. Trong phạm vi

| Nhóm | Rule | Cần dữ liệu ngoài? | Đợt |
| :--- | :--- | :--- | :---: |
| Ngày tháng | `CONTENT-DATE-INVALID`, `CONTENT-DATE-WEEKDAY`, `CONTENT-YEAR-RANGE` | Không | 1 |
| Viện dẫn | `CONTENT-REF-AFTER-ISSUE`, `CONTENT-BASIS-ORDER` | Không (thứ bậc cố định trong code, cần duyệt pháp lý) | 1 |
| Hạn và nơi nhận | `CONTENT-DEADLINE-PAST`, `CONTENT-RECIPIENT-MISMATCH` | Không | 1 |
| Số liệu | `CONTENT-TEXT-PERCENT`, `CONTENT-TABLE-TOTAL`, `CONTENT-TABLE-PERCENT` | Không | 2 |
| Thời sự 2025 — địa giới | `CURRENCY-DISTRICT-LEVEL`, `CURRENCY-FORMER-PROVINCE`, `CURRENCY-ADDRESS-3LEVEL` | Có sẵn: `administrative_units.json`, `historical_administrative_aliases.json` | 3a |
| Thời sự 2025 — bộ máy, văn bản | `CURRENCY-ORG-ABOLISHED`, `CURRENCY-REF-EXPIRED`, `CURRENCY-REF-AMENDED` | Phải xây mới và duyệt pháp lý | 3b |

### 1.2. Ngoài phạm vi

- **Đã có, không làm trùng:** đánh số Điều không liên tục (`ND30-PL1-M2-K6D-ARTICLE`), viện dẫn lần đầu chưa đầy đủ (`ND30-PL1-M2-K6B-CITE`), ngày viện dẫn viết tắt (`K6B-DATE`).
- **Để sau (Đợt 4, cần đánh giá riêng):** chữ viết tắt dùng trước khi giải thích, họ tên một người viết không thống nhất, chỗ trống mẫu chưa điền, kế hoạch thiếu phần thường có. Các rule này dễ báo nhầm, cần corpus lớn hơn trước khi làm.
- Không làm: OCR, sổ văn bản, soạn hàng loạt, tổng hợp báo cáo, nút Ribbon mới (xem DEC-035).

## 2. DANH MỤC RULE

Mức độ: `Error` chỉ dùng khi lỗi chắc chắn và kiểm chứng được bằng tính toán; còn lại `Warning` hoặc `Suggestion`. Chỉ `Error` mới được tô đỏ (DEC-036).

### Đợt 1 — ngày tháng, viện dẫn, nơi nhận

1. **`CONTENT-DATE-INVALID`** — *Error*. Ngày không tồn tại: `30/02/2026`, `31/4/2026`, `ngày 29 tháng 02 năm 2026` (năm không nhuận).
   - Nhận: `d/m/yyyy`, `dd/mm/yyyy`, `ngày d tháng m năm yyyy`.
   - Không nhận: ký hiệu văn bản (`số 30/02/QĐ-…`, `12/2025/NĐ-CP`), phân số, số điện thoại, khoảng `30/02-05/03` không có năm.
   - Comment: `Hiện tại: Ngày 30/02/2026 không tồn tại.` / `Yêu cầu đúng: Kiểm tra lại ngày; tháng 02/2026 có 28 ngày.`
2. **`CONTENT-DATE-WEEKDAY`** — *Error*. "Thứ Hai, ngày 17/3/2026" trong khi 17/3/2026 là thứ Ba. Chỉ xét khi tên thứ đứng sát ngày (cách tối đa 3 token, trong cùng đoạn).
3. **`CONTENT-YEAR-RANGE`** — *Warning*. Khoảng năm ngược: "giai đoạn 2030 - 2026".
4. **`CONTENT-REF-AFTER-ISSUE`** — *Warning*. Viện dẫn văn bản có ngày ban hành **sau** ngày ban hành của chính văn bản. Bỏ qua khi ngày ban hành để trống chờ ký.
5. **`CONTENT-BASIS-ORDER`** — *Warning*. Các dòng căn cứ (`legalBasis`) không theo thứ bậc hiệu lực (Hiến pháp → luật/bộ luật → nghị quyết Quốc hội → pháp lệnh → nghị định → quyết định Thủ tướng → thông tư …). Bảng thứ bậc nằm trong code, có trích dẫn nguồn, phải qua duyệt pháp lý. Không áp dụng cho văn bản Đảng (HD 05) trong đợt này.
6. **`CONTENT-DEADLINE-PAST`** — *Warning*. Câu giao hạn ("trước ngày", "chậm nhất ngày", "hạn chót") có ngày sớm hơn ngày ban hành.
7. **`CONTENT-RECIPIENT-MISMATCH`** — *Warning*. Công văn có "Kính gửi" nhưng khối "Nơi nhận" không có "- Như trên;" và cũng không liệt kê lại nơi được kính gửi.

### Đợt 2 — số liệu

8. **`CONTENT-TEXT-PERCENT`** — *Error*. Trong lời văn: "đạt 45/50 (95%)" khi 45/50 = 90%. Dung sai làm tròn theo số chữ số thập phân được ghi.
9. **`CONTENT-TABLE-TOTAL`** — *Error*. Dòng "Tổng cộng/Tổng số/Cộng" không bằng tổng các dòng phía trên, theo từng cột. Chỉ kiểm khi:
   - bảng phẳng: không có ô gộp, không có dòng phân cấp (`I.`, `1.1`, `a)`, `- …`, "trong đó");
   - cột là số đọc được không mơ hồ theo kiểu Việt Nam (`.` hàng nghìn, `,` thập phân); gặp `1,250` hay `1.25` không rõ kiểu thì bỏ cả cột;
   - tiêu đề cột không thuộc loại không cộng (năm, mã, đơn giá, bình quân, tỷ lệ, xếp hạng, ghi chú).
10. **`CONTENT-TABLE-PERCENT`** — *Warning*. Cột tỷ lệ % lệch với cặp cột tử/mẫu. Chỉ khi ít nhất 3 dòng và ≥ 80% số dòng khớp cùng một cặp cột; báo các dòng lệch.

### Đợt 3a — địa giới 2025 (dữ liệu đã có)

Áp dụng khi **ngày ban hành ≥ 01/07/2025** (trường `effectiveFromUtc` của rule). Không báo nếu ngữ cảnh lịch sử rõ ràng: "(cũ)", "trước đây", "trước sắp xếp", "nguyên là"; hoặc nằm trong viện dẫn văn bản ban hành trước ngày đó (ví dụ "Quyết định số … ngày 12/3/2024 của Ủy ban nhân dân huyện X" là hợp lệ).

11. **`CURRENCY-DISTRICT-LEVEL`** — *Warning*. Nhắc đơn vị hoặc cơ quan cấp huyện như đang tồn tại: "huyện/quận/thị xã/thị trấn + tên", "UBND huyện", "cấp huyện", "thành phố thuộc tỉnh". Tên thành phố trực thuộc trung ương (6 mục `CentrallyGovernedCity`) không bị báo.
12. **`CURRENCY-FORMER-PROVINCE`** — *Warning*. Tên tỉnh trong `historical_administrative_aliases.json` (29 mục) xuất hiện sau `effectiveTo` của mục đó; `Yêu cầu đúng` nêu đơn vị kế nhiệm (`successorName`).
13. **`CURRENCY-ADDRESS-3LEVEL`** — *Suggestion*. Địa chỉ "xã X, huyện Y, tỉnh Z". Nếu "xã X" có trong danh mục xã hiện hành thuộc tỉnh Z thì gợi ý "xã X, tỉnh Z"; nếu không có thì yêu cầu kiểm tra tên xã mới. Không bỏ cấp huyện một cách máy móc, vì nhiều xã cũng đã sáp nhập.

### Đợt 3b — bộ máy và hiệu lực văn bản (cần dữ liệu mới)

14. **`CURRENCY-ORG-ABOLISHED`** — *Warning*. Tên cơ quan, tổ chức, chức danh không còn sau sắp xếp; `Yêu cầu đúng` nêu cơ quan kế nhiệm.
15. **`CURRENCY-REF-EXPIRED`** — *Warning*. Viện dẫn văn bản đã hết hiệu lực trước ngày ban hành.
16. **`CURRENCY-REF-AMENDED`** — *Suggestion*. Viện dẫn văn bản đã được sửa đổi, bổ sung nhưng không kèm văn bản sửa đổi. Ví dụ đã có trong repo: Phụ lục I NĐ 78/2025/NĐ-CP được thay bởi Phụ lục I NĐ 187/2025/NĐ-CP (`VbqpplRegimePolicy.cs`).

Hai bộ dữ liệu mới (Mục 3.3) phải có số hiệu văn bản nguồn, ngày hiệu lực và người duyệt cho **từng mục**; thiếu nguồn thì mục đó không được đóng gói.

## 3. THIẾT KẾ KỸ THUẬT & FILE CẦN TÁC ĐỘNG

### 3.1. Tầng Core (`src/ChuanHoa.Client.Core/`)

**Thành phần dùng chung (mới, `Scanning/Content/`):**

1. `IssuedDateResolver.cs` — đọc ngày ban hành từ đoạn có vai trò `placeAndIssuedDate`. Trả về một trong ba trạng thái: `Known(date)`, `YearOnly(year)` (ngày/tháng để trống chờ ký), `Unknown`. Mọi rule phụ thuộc ngày ban hành bỏ qua khi không phải `Known` (riêng Đợt 3 chấp nhận `YearOnly` ≥ 2026).
2. `VietnameseDateExtractor.cs` — tìm ngày trong đoạn, trả về span chính xác, tính hợp lệ, ngữ cảnh (tên thứ đứng trước; từ khóa hạn; nằm trong viện dẫn). Phân biệt ngày với ký hiệu văn bản dựa trên regex viện dẫn sẵn có.
3. `LegalCitationExtractor.cs` — tách regex `Citation` đang nằm trong `CanonicalRuleScanner.cs` (dòng 38, dùng `VietnameseLegalDocumentVocabulary`) ra dùng chung; thêm đọc ngày ban hành và cơ quan ban hành của văn bản được viện dẫn. K6B dùng lại đúng lớp này để không lệch hành vi.
4. `VietnameseNumberParser.cs` — đọc số kiểu Việt Nam, trả `Number | Dash | Ambiguous | NotNumber`. Logic dấu phân cách hiện chỉ có trong lệnh VSTO (`WordLocalCommandRuntime.cs`, "Dấu phẩy thập phân"); bản Core viết mới, có test chung để hai bên không lệch.
5. `TableGridBuilder.cs` — dựng lưới từ `LocalParagraphSnapshot` (`TableIndex`, `RowIndex`, `CellIndex`) và `LocalTableSnapshot`; từ chối bảng `HasMergedCells` hoặc `IsNested` trong Đợt 2.

**Scanner và rule pack:**

6. `Scanning/ContentReviewScanner.cs` (mới) — cùng khuôn `LatexTypographicScanner`: `ScanDetailed(snapshot, rules, roles, ct)` trả `ContentReviewScanOutcome` gồm findings, `NotEvaluatedRuleCodes` và profile. Chỉ chạy rule có `profile.IsRuleEnabled(code)`.
7. `Rules/LocalRulePack.cs` — thêm `ContentReviewRuleCodes` (danh sách đóng 16 mã) và `ContentReviewAdvisoryProfile` (code `ContentReview`, `detectorPolicyVersion`, ngưỡng: số dòng tối thiểu của bảng, tỷ lệ dòng khớp công thức %, khoảng cách tối đa giữa tên thứ và ngày). Parser từ chối mã lạ, mã trùng và **mọi** mục `autoFix`.
8. `Rules/BundledRulePack.cs` — thêm profile `ContentReview` với `enabled="false"`; nạp thêm `historical_administrative_aliases.json` (hiện chưa được nạp) và hai bộ dữ liệu Đợt 3b khi có.
9. `Scanning/CanonicalRuleScanner.cs` — gọi `ContentReviewScanner` sau `LatexTypographicScanner` trong `ScanFormatDetailed`; mở rộng `CanonicalFormatScanOutcome`; đưa mã mới vào `AllRegisteredRuleCodes`.
10. `Scanning/LocalScanModels.cs` / `LocalDocumentScanner.cs` — `LocalScanResult` thêm `ContentReviewEnabled` và danh sách rule chưa đánh giá, giống `AcademicTypographyEnabled`.

**Annotation:**

11. `Annotations/AnnotationContracts.cs` — thêm `AnnotationSourceFamily.ContentReview = 7` và `Currency2025 = 8`.
12. `Annotations/AnnotationSourceFamilyResolver.cs` — ánh xạ tiền tố `CONTENT-` và `CURRENCY-`.
13. `Annotations/AnnotationSeverityResolver.cs` và `AnnotationPresentationPolicy.cs` — chỉ `Error` được tô đỏ; nhóm tiêu đề "Nội dung" và "Thời sự 2025" khi gom comment.

### 3.2. Tầng VSTO (`src/ChuanHoa.AddIn.Vsto/`)

1. `Runtime/WordOneClickRuntime.cs` — trong `IsExplicitReportOnlyFinding`, khai báo tường minh `StartsWith("CONTENT-")` và `StartsWith("CURRENCY-")` là report-only. 1-Click giữ nguyên comment của hai nhóm nếu finding vẫn còn sau khi quét lại.
2. `Runtime/RibbonRuntime.cs` — thông báo sau `btnKiemTra` thêm hai dòng: `Nội dung cần xem lại: N` và `Thời sự 2025: M`, kèm trạng thái profile `ContentReview` (bật/tắt theo gói có chữ ký), giống dòng AcademicTypography hiện có.
3. `Runtime/WordFindingAnnotationAdapter.cs` — không đổi cơ chế neo; chỉ kiểm tra nhóm mới đi qua đúng đường ownership theo lane `format`.
4. **Không đổi Ribbon**: vẫn 39 control (ADR-015). Nút riêng là phương án thay thế, xem DEC-035.
5. `WordDocumentSnapshotBuilder.cs` — dự kiến không đổi; chỉ bổ sung nếu test cho thấy đoạn trong ô bảng thiếu `RowIndex`/`CellIndex`.

### 3.3. Gói quy tắc, dữ liệu và công cụ

1. `shared/rules/canonical/content-review-draft.v1.json` (mới) — 16 rule, `lifecycleStatus = Draft`, `fixPolicy = ReportOnly`, `legalReview.status = Unreviewed`, `effectiveFromUtc = 2025-07-01` cho nhóm địa giới; `provenance.sourceKind = PRODUCT_SPEC` trỏ tới tài liệu này kèm SHA-256. Validator hiện chỉ bắt buộc có `regimeCode`; dùng `CONTENT_REVIEW` và `CURRENCY_2025`.
2. `shared/dictionaries/abolished_organizations.json` và `legal_instrument_status.json` (mới, Đợt 3b) — mỗi mục có: mẫu nhận diện, ngày hết hiệu lực/sắp xếp, đơn vị/văn bản kế nhiệm, số hiệu và ngày của văn bản nguồn, URL Công báo, người duyệt. Ghi vào `reference_data_manifest.json`; tài liệu nguồn ở `shared/docs/data/`.
3. `tools/validation/validate_reference_data.py` — kiểm tra hai bộ dữ liệu mới: NFC, không trùng, đủ metadata nguồn, ngày hợp lệ, checksum.
4. `tools/vsto/validate_vsto_source.py` — **bắt buộc sửa**, nếu không validator sẽ bỏ sót nhóm mới:
   - thêm đường dẫn `ContentReviewScanner.cs` vào nguồn quét;
   - mở rộng regex tiền tố thành `(?:ND30|ND187|HD05|FORMAT|SPELLING|LOCAL-TYPO|LATEX|CONTENT|CURRENCY)`;
   - thêm tập `expected_content_codes` đóng như `expected_latex_codes`;
   - chấp nhận `CONTENT-`/`CURRENCY-` chỉ khi `IsExplicitReportOnlyFinding` có đúng hai câu `StartsWith` report-only.

## 4. KIỂM THỬ

### 4.1. Unit test (`tests/ChuanHoa.Client.Core.Tests/Scanning/Content/`)

- `VietnameseDateExtractorTests` — 29/02/2024 hợp lệ, 29/02/2026 không hợp lệ, 31/4 không hợp lệ; `12/2025/NĐ-CP`, `số 30/02/QĐ-UBND`, số điện thoại không phải ngày; span chính xác với Unicode tổ hợp.
- `IssuedDateResolverTests` — đủ ngày; "ngày     tháng     năm 2026"; thiếu dòng địa danh; văn bản Đảng.
- `LegalCitationExtractorTests` — đọc đúng loại, số, ngày, cơ quan; K6B cho kết quả giống trước khi tách lớp.
- `VietnameseNumberParserTests` — `1.250` (nghìn), `1.250,5`, `1,25`, `1,250` (mơ hồ), `-`, `x`, ô trống.
- `TableGridBuilderTests` — bảng phẳng; bảng gộp ô và bảng lồng bị từ chối.
- Mỗi rule có fixture **dương, âm và biên** theo ADR-009; tên fixture ghi vào `fixtures.*FixtureIds` của rule canonical.
- `LocalRulePack` — profile mặc định tắt; bật qua payload ký; mã lạ, mã trùng, mục `autoFix` đều làm hỏng gói; phiên bản detector không hỗ trợ thì tắt.
- `AnnotationSourceFamilyResolver` — hai tiền tố mới; mã `CONTENT` không bị xếp vào `Unknown`.

### 4.2. Validator và nguồn

- Test âm cho `validate_vsto_source.py`: thêm một mã `CONTENT-` giả không có report-only phải làm validator fail.
- `validate_reference_data.py` fail khi một mục dữ liệu Đợt 3b thiếu nguồn.

### 4.3. Corpus độ chính xác

- `ContentReviewGoldenCorpusTests` theo khuôn `AccuracyGoldenCorpusTests`: văn bản tổng hợp có lỗi cài sẵn (đo bỏ sót) và văn bản sạch (đo báo nhầm).
- **Corpus báo nhầm thực tế**: chạy trên chính các văn bản pháp lý trong repo (`Nghị định 30.doc`, `Hướng dẫn 05.docx`, `shared/docs/extracted_text/*.txt`). Các văn bản này chứa rất nhiều ngày, viện dẫn và bảng, nên là phép thử báo nhầm tốt. Yêu cầu: **0 finding `Error`**; mọi `Warning` phải được xem tay và ghi lý do.
- Văn bản ban hành trước 01/07/2025 trong corpus không được sinh finding `CURRENCY-*`.

### 4.4. Word smoke

- DOC/DOCX, `Document1` chưa lưu; profile `ContentReview` tắt/bật; quét lặp, xóa annotation, 1-Click không đổi chữ của finding nhóm mới.
- Hiệu năng: tài liệu 100 trang, benchmark 10 vòng; thời gian quét `format` tăng không quá 15% so với median hiện tại (6,17 giây cho full format+spelling).

## 5. QUYẾT ĐỊNH CẦN CHỐT (đề xuất bổ sung `Decision_Register.md`)

| ID đề xuất | Câu hỏi | Khuyến nghị |
| :--- | :--- | :--- |
| DEC-035 | Chạy ở đâu trên Ribbon | Gộp vào "Kiểm tra thể thức", giữ 39 control. Nút riêng "Kiểm tra nội dung" cần cập nhật Ribbon contract và ADR mới |
| DEC-036 | Mức độ và tô đỏ | Chỉ `Error` (ngày không tồn tại, thứ lệch ngày, % và tổng sai) được tô đỏ; còn lại comment |
| DEC-037 | Nguồn, người duyệt và chu kỳ cập nhật dữ liệu Đợt 3b | Một người duyệt pháp lý ký từng mục; cập nhật qua gói quy tắc có chữ ký, không cần cài lại |
| DEC-038 | Tự sửa trong tương lai | Không tự sửa trong kế hoạch này. Ứng viên duy nhất sau này là `CURRENCY-ADDRESS-3LEVEL` khi tên xã khớp danh mục, qua `SignedFixPlanConfirm` |
| DEC-039 | Gói thương mại | Thuộc `FORMAT_SCAN` hiện có, hoặc tách tính năng `CONTENT_REVIEW` trong `ProductFeaturePolicy` |

Đề xuất ghi **ADR-017 — Rà soát nội dung là nhóm advisory, report-only, bật bằng profile có chữ ký** vào `Architecture_Decisions.md` khi DEC-035 và DEC-036 được chốt.

## 6. GIAI ĐOẠN VÀ CỔNG HOÀN THÀNH

- [ ] **Giai đoạn 0 — Nền**
  1. Chốt DEC-035, DEC-036; ghi ADR-017.
  2. Thêm `ContentReviewRuleCodes`, profile typed (tắt), file canonical draft 16 rule.
  3. Sửa `validate_vsto_source.py` và test âm của nó.
  - *Cổng*: full suite PASS; validator PASS; profile tắt không sinh finding nào.
- [ ] **Giai đoạn 1 — Đợt 1, chạy trọn từ Core đến Word**
  1. Năm thành phần dùng chung ở Mục 3.1 (trừ `TableGridBuilder`).
  2. Bảy rule Đợt 1; nối vào `ScanFormatDetailed`; source family; report-only trong 1-Click; dòng tổng kết trong `RibbonRuntime`.
  - *Cổng*: fixture dương/âm/biên PASS; corpus văn bản pháp lý 0 `Error`; Word smoke DOC/DOCX với profile bật.
- [ ] **Giai đoạn 2 — Đợt 2, số liệu**
  1. `VietnameseNumberParser`, `TableGridBuilder`, ba rule số liệu.
  - *Cổng*: corpus bảng nhiều cấp, bảng có ô gộp, bảng có cột năm/đơn giá đều 0 báo nhầm.
- [ ] **Giai đoạn 3a — Địa giới 2025**
  1. Nạp `historical_administrative_aliases.json`; ba rule địa giới với `effectiveFromUtc`.
  - *Cổng*: văn bản trước 01/07/2025 và viện dẫn văn bản cũ không bị báo.
- [ ] **Giai đoạn 3b — Bộ máy và hiệu lực văn bản** (phụ thuộc DEC-037)
  1. Hai bộ dữ liệu mới, tài liệu nguồn, validator; ba rule còn lại.
  - *Cổng*: mọi mục dữ liệu có nguồn và người duyệt; `validate_reference_data.py` PASS.
- [ ] **Giai đoạn 4 — Phát hành**
  1. Duyệt pháp lý từng rule, chuyển `legalReview = Approved`, `implementation = ImplementedVerified`, gắn fixture ID.
  2. Ký profile `ContentReview` bật; benchmark hiệu năng; cập nhật `Implementation_Status.md`, `Test_Evidence.md`, `Execution_Board.md`.
  - *Cổng*: release canonical đạt điều kiện `Published` của ADR-009.

## 7. RỦI RO

| Rủi ro | Cách giảm |
| :--- | :--- |
| Báo nhầm ngày trong ký hiệu, số điện thoại, phân số | Ưu tiên khớp regex viện dẫn trước; corpus văn bản pháp lý; 0 `Error` là cổng bắt buộc |
| Văn bản dự thảo chưa có ngày ban hành | `IssuedDateResolver` trả `Unknown`/`YearOnly`; rule phụ thuộc ngày ghi vào `NotEvaluatedRuleCodes` thay vì đoán |
| Nhắc địa danh cũ hợp lệ (lịch sử, viện dẫn văn bản cũ) | Lọc ngữ cảnh lịch sử và viện dẫn có ngày trước mốc; mức `Warning`, không tô đỏ |
| Dữ liệu bộ máy, văn bản lỗi thời hoặc sai | Mỗi mục có nguồn và người duyệt; cập nhật qua gói quy tắc có chữ ký; `effectiveUntilUtc` cho mục tạm thời |
| Bảng phức tạp bị cộng sai | Chỉ kiểm bảng phẳng; số mơ hồ bỏ cả cột; % chỉ kiểm khi đa số dòng đã khớp công thức |
| Tăng thời gian quét | Một lượt duyệt đoạn chung cho mọi rule; ngân sách ≤ 15% trên benchmark 100 trang |

## 8. TRẠNG THÁI TRIỂN KHAI (bản 1.0.0.203)

- **Đã làm:** 13 rule của Đợt 1, 2 và 3a trong `Scanning/Content/ContentReviewScanner.cs`, cùng các thành phần dùng chung (`VietnameseDateExtractor`, `IssuedDateResolver`, `LegalCitationExtractor`, `VietnameseNumberParser`, `TableGridBuilder`) và `Rules/AdministrativeReferenceData.cs`. Profile typed `ContentReview` trong `LocalRulePack.cs`; parser chấp nhận nhiều profile, từ chối mọi mục `autoFix`.
- **Khác kế hoạch:** profile `ContentReview` **đang bật** trong `BundledRulePack` (gói được bảo vệ bằng chữ ký assembly/bộ cài) để dùng ngay; tắt bằng `enabled="false"`. DEC-035/036/038/039 áp dụng theo khuyến nghị: chạy trong "Kiểm tra thể thức", chỉ `Error` tô đỏ, không tự sửa, thuộc `FORMAT_SCAN`.
- **1-Click:** `IsExplicitReportOnlyFinding` khai báo `CONTENT-`/`CURRENCY-` là report-only; mọi đường tự sửa hiện có giữ nguyên.
- **Validator:** `validate_vsto_source.py` quét tiền tố `CONTENT|CURRENCY`, đối chiếu danh sách đóng 13 mã và chỉ chấp nhận xác nhận report-only.
- **Test:** `ContentReviewScannerTests` (43 ca) gồm parser profile, từng rule và corpus `shared/docs/extracted_text` không có `Error`.
- **Chưa làm:** Đợt 3b (cần dữ liệu có duyệt pháp lý), tệp canonical `content-review-draft.v1.json`, duyệt pháp lý từng rule, Word smoke có tài liệu thật cho nhóm mới.
