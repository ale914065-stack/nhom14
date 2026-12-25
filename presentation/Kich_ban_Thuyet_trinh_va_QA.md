# KỊCH BẢN THUYẾT TRÌNH 4 LƯỢT NỐI TIẾP & BỘ 12 CÂU HỎI PHẢN BIỆN (Q&A)

**Đề tài:** Nghiên cứu mô hình đối khớp sản phẩm đa phương thức thích nghi với nhiễu dữ liệu trong thương mại điện tử (**NAM-PM v2.5**)  
**Nhóm 14 — Học phần Học máy (ICTU 2026) — GVHD: TS. Trần Quang Quý**  
**Bố cục slide:** 22 Slide chuẩn phông ICTU (`Phông pp-ictu.pptx`), **mỗi thành viên lên đúng 1 lượt liên mạch** (chỉ chuyển mic đúng 3 lần).  
**Tổng thời lượng đề xuất:** ~15 phút thuyết trình + 3 phút Demo trực tiếp + Q&A.

---

## PHẦN 1: PHÂN CÔNG 4 LƯỢT THUYẾT TRÌNH NỐI TIẾP (22 SLIDE)

| Lượt | Thành viên | MSSV | Slide liền mạch | Thời lượng | Trọng tâm cần nắm chắc | Câu Q&A phụ trách |
| :---: | :--- | :---: | :---: | :---: | :--- | :---: |
| **Lượt 1** | **Dương Công Lực** | `DTC235200479` | **Slide 1 – 7** *(bìa + lộ trình + Phần 1)* | ~4 phút | Đặt vấn đề, 4 dạng nhiễu, CLIP/GMU/SCE, kiến trúc lõi QCA-Gate & **nâng cấp 5 tầng NAM-PM v2.5** | Câu **3, 5, 11, 12** |
| **Lượt 2** | **Lê Thanh An** *(Trưởng nhóm)* | `DTC235200003` | **Slide 8 – 12** *(Phần 2)* | ~3,5 phút | Kiểm toán 0% rò rỉ (loại 33 mã trùng ABO), benchmark 8 mô hình (95% CI), Stress-test 0%→50% & biểu đồ **QCA-Gate** | Câu **1, 2, 4** |
| **Lượt 3** | **Lê Mạnh Thắng** | `DTC235200866` | **Slide 13 – 16** *(Phần 3)* | ~3 phút | Nhiễu nhãn 0%→30% (+3,47%), phân tích lỗi & 4 Case Studies, Lazada VN Zero-Shot & **8 miền OOD v2.5** (`F1 0,9841`) | Câu **6, 7, 8, 9** |
| **Lượt 4** | **Nguyễn Tuấn Vũ** | `DTC235200996` | **Slide 17 – 22 + Demo** *(Phần 4)* | ~4,5 phút + Demo | Web Workbench & Gom cụm, Extension Shopee/Lazada `v2.3`, Tự học liên tục, Tiến độ 5 GĐ, Kết luận & **chạy Demo trực tiếp** | Câu **9, 10, 12** |

### Câu nối chuyển mic giữa 4 lượt
- **Lực kết thúc Slide 7 → gọi An:** *"Đó là toàn bộ thiết kế kiến trúc từ NAM-PM lõi đến bản nâng cấp 5 tầng v2.5. Sau đây bạn **Lê Thanh An** sẽ trình bày Phần 2: kiểm toán dữ liệu và các bài Stress-test nhiễu đầu vào."*
- **An kết thúc Slide 12 → gọi Thắng:** *"Như vậy QCA-Gate thích nghi rất tốt trước nhiễu đầu vào. Tiếp theo bạn **Lê Mạnh Thắng** sẽ trình bày Phần 3 về chống chịu nhiễu nhãn, phân tích các ca lỗi thực tế và kiểm chứng 8 miền OOD."*
- **Thắng kết thúc Slide 16 → gọi Vũ:** *"Để chứng minh hệ thống vận hành mượt mà ngoài thực tế Shopee/Lazada, sau đây bạn **Nguyễn Tuấn Vũ** sẽ trình bày Phần 4, tổng kết dự án và chạy Demo trực tiếp."*
- **Vũ kết thúc Slide 22:** *"Em xin cảm ơn thầy Trần Quang Quý và các bạn đã lắng nghe. Sau đây em xin chạy Demo trực tiếp NAM-PM v2.5 và cả nhóm rất mong nhận được câu hỏi góp ý từ thầy ạ!"*

---

## PHẦN 2: KỊCH BẢN CHẠY DEMO TRỰC TIẾP NAM-PM v2.5 (3 PHÚT)

1. **Chuẩn bị trước giờ bảo vệ 5 phút:** Bấm đúp `Mo_App_ThucTe_Nhom14.bat` (mở sẵn `http://127.0.0.1:8000`) và mở sẵn 1 tab tìm kiếm Shopee đã cài `chrome_extension` bản mới.
2. **Màn 1 — So sánh cặp 1-vs-1 (chứng minh QCA-Gate):**
   - Chọn mẫu thực tế → bật nhiễu Ảnh B = **Banner khuyến mãi** (nhấn mạnh `g_img` tụt xuống, `g_txt` tăng vọt).
   - Đổi Ảnh B sang **Mất ảnh (Missing)** → rồi đổi sang Ảnh sạch + **Tiêu đề Spam Shopee** → chỉ ngay cho thầy thấy trọng số đảo chiều tức thì, đối chiếu trực tiếp với `Naive Fusion`.
3. **Màn 2 — Gom cụm & So giá đa sàn:**
   - Mở tab **Gom cụm & CSV** → bấm chạy 1 chạm **Bộ mẫu đa sàn (33 tin có nhiễu)** hoặc **Dán nhanh 8 SP mẫu**.
   - Chỉ rõ: AI gom chuẩn các shop bán cùng 1 món xếp từ **Giá rẻ nhất** và tự chặn cặp cùng hãng khác loại (`Mediheal` son dưỡng ≠ tẩy tế bào chết).
4. **Màn 3 — Tiện ích Shopee thật & Học liên tục (v2.5):**
   - Chuyển sang tab Shopee → bấm icon **NAM-PM** hiện bảng danh sách các shop xếp theo giá rẻ nhất nổi ngay trên trang.
   - Quay về Workbench → mở tab **Học liên tục (v2)** giới thiệu kho `Live Data Lake`, lịch sử các phiên bản mô hình đã nâng cấp (`holdout=True`), nút xuất Excel CSV/ZIP có ngày giờ và sao lưu đám mây Hugging Face.

---

## PHẦN 3: 12 CÂU HỎI PHẢN BIỆN KHÓ CỦA GIẢNG VIÊN & CÁCH TRẢ LỜI CHUẨN

### Câu 1: *Tại sao trên tập sạch ABO, mô hình cổ điển `TF-IDF + LogReg` đạt F1 = 0,9901 cao hơn cả NAM-PM (0,9643)? Vậy cần gì học sâu?*
> **Trả lời chuẩn:** Đây là điểm nhóm đã chủ động phân tích minh bạch ở Chương 4. Trong bộ ABO gốc, tiêu đề vế phải (`right_text`) được tạo bằng cách trích một cửa sổ từ nguyên vẹn từ tiêu đề gốc (`left_text`) nên tỷ lệ trùng khớp từ vựng chính xác trên tập sạch rất cao, cực kỳ có lợi cho TF-IDF. Tuy nhiên, ngoài thực tế sàn Shopee/Lazada, hai shop hiếm khi viết giống nguyên từ vựng, chưa kể tiêu đề bị sai chính tả, spam từ khóa SEO hoặc để trống — khi đó mô hình thuần từ vựng TF-IDF gần như mất hoàn toàn tín hiệu, trong khi **NAM-PM** kết hợp hình ảnh và ngữ nghĩa CLIP vẫn giữ F1 = 0,8925 dưới spam SEO và 0,8748 khi mất hoàn toàn tiêu đề.

### Câu 2: *Làm sao chứng minh NAM-PM thắng `Naive Fusion` là nhờ kiến trúc `QCA-Gate`, chứ không phải chỉ nhờ có thêm dữ liệu tăng cường (Noise Augmentation)?*
> **Trả lời chuẩn:** Nhóm đã thiết kế riêng một mô hình đối chứng kiểm soát là **`M4b_Naive_Fusion_NoiseAug`** — dùng đúng kiến trúc ghép nối tĩnh nhưng huấn luyện với **cùng tỷ lệ tăng cường nhiễu 28% ảnh + 28% chữ** hệt như NAM-PM. Kết quả trên mọi mức nhiễu, NAM-PM vẫn vượt xa `Naive+NoiseAug`: +3,52% ở 50% nhiễu hỗn hợp (0,9458 vs 0,9106), +8,91% ở Spam SEO (0,8925 vs 0,8034) và +9,13% khi thiếu tiêu đề (0,8748 vs 0,7835). Điều đó chứng minh phần chênh lệch đến trực tiếp từ **QCA-Gate + Cross-Modal Bridge**.

### Câu 3: *Tại sao khi một bên mất hoàn toàn tiêu đề (`txt_missing`), NAM-PM đạt F1 = 0,8748 — cao hơn cả mô hình chuyên dùng ảnh `CLIP Image-Only` (0,8584)?*
> **Trả lời chuẩn:** Vì trong kịch bản thực tế có tính bất đối xứng (một shop đăng thiếu tiêu đề nhưng tin đăng chuẩn đối diện vẫn có đủ ảnh và tiêu đề). Nhờ nhánh **Cross-Modal Bridge** tận dụng không gian ngữ nghĩa chung của CLIP, NAM-PM không chỉ so ảnh với ảnh mà còn đối chiếu chéo **ảnh của tin đăng mất chữ với tiêu đề sạch của tin đăng kia**, mang lại thêm thông tin ngữ nghĩa mà mô hình chỉ dùng ảnh không có.

### Câu 4: *Tại sao phải chia tập Train/Val/Test theo `item_id` thay vì `train_test_split` ngẫu nhiên trên bảng các cặp?*
> **Trả lời chuẩn:** Nếu chia ngẫu nhiên theo cặp, cùng một sản phẩm A có thể xuất hiện trong cặp `(A, B)` ở Train và `(A, C)` ở Test, khiến mô hình học thuộc lòng đặc trưng riêng của sản phẩm A (data leakage) và tạo ra điểm số ảo. Khi kiểm toán bộ ABO gốc, nhóm thậm chí phát hiện 33 `item_id` bị trùng giữa Train/Test công bố ban đầu và đã loại bỏ triệt để để đảm bảo độ giao thoa bằng **0**.

### Câu 5: *12 tín hiệu chất lượng nội tại $q_I, q_T$ có dùng thông tin nhãn hay biết trước loại nhiễu không?*
> **Trả lời chuẩn:** Hoàn toàn **không**. Toàn bộ 6 tín hiệu ảnh (phương sai Laplacian đo độ nét, độ bão hòa dải viền 18% bắt banner, cờ ảnh phẳng, entropy...) và 6 tín hiệu chữ (độ dài, tỷ lệ từ khóa spam, mã số, đa dạng từ) đều tính trực tiếp từ đầu vào thô lúc suy luận với chi phí dưới 1 ms, không dùng nhãn và không biết trước loại nhiễu. Bộ chuẩn hóa `StandardScaler` cũng chỉ khớp duy nhất trên tập Train.

### Câu 6: *Hàm mất mát `NAM-Loss` chống nhiễu nhãn bằng cơ chế toán học nào?*
> **Trả lời chuẩn:** Kết hợp 2 lớp bảo vệ: (1) **Symmetric Cross-Entropy (SCE)** bổ sung thành phần Reverse Cross-Entropy bị chặn cận trên để hạn chế gradient bùng nổ khi nhãn bị đảo ngược; (2) **Warmup Confidence Re-weighting** tận dụng hiện tượng *early-learning*: sau 4 epoch đầu học quy luật sạch, các mẫu có mất mát vượt xa trung vị mini-batch bị giảm trọng số theo hàm mũ. Kết quả ở 30% nhãn sai + 30% nhiễu đầu vào, NAM-PM giữ F1 = 0,9233 (cao hơn Naive BCE +3,47%).

### Câu 7: *Vì sao khi đánh giá Zero-Shot trên Lazada Việt Nam 2024, ROC-AUC đạt tới 0,91 nhưng F1 chỉ khoảng 0,75–0,77?*
> **Trả lời chuẩn:** Đây là hiện tượng dịch chuyển phân phối xác suất khi chuyển miền Zero-Shot từ tiếng Anh (ABO) sang tiếng Việt (Lazada VN qua `clip-ViT-B-32-multilingual-v1`). ROC-AUC = 0,9099 (so với Naive Fusion sụp xuống 0,4586) chứng tỏ NAM-PM vẫn xếp hạng tách biệt sản phẩm khớp/khác rất tốt; F1 thấp hơn chỉ do nhóm giữ nguyên ngưỡng cố định `0,56` từ tập ABO. Khi hiệu chỉnh ngưỡng và thích nghi nhẹ ở bản v2.5 trên tập Lazada mở rộng (1.489 SP), Unseen Test đạt **AUC = 0,9966 và F1 = 0,9624**.

### Câu 8: *Nếu CẢ ảnh lẫn tiêu đề của cùng một tin đăng đều bị phá hủy hoàn toàn thì mô hình xử lý thế nào?*
> **Trả lời chuẩn:** Khi cả hai phương thức cùng mất thông tin, đây là giới hạn lý thuyết của mọi mô hình 2 kênh. Hướng giải quyết là bổ sung phương thức thứ 3 (thuộc tính bảng: giá bán, mã vạch GTIN, dung tích, thương hiệu) kết hợp ước lượng độ bất định (*Conformal / Temperature Scaling*) để tự động chuyển các ca bất định cao cho kiểm duyệt viên.

### Câu 9: *Ca lỗi combo 3 chai vs 1 chai dầu xả (Slide 15) giải quyết ra sao?*
> **Trả lời chuẩn:** Ở bản v1, biểu diễn toàn cục của CLIP kém nhạy với chữ số đóng gói nhỏ (`Pack of 3` vs `1 chai`). Trong **bản v2.5**, nhóm đã khắc phục triệt để bằng việc tích hợp **`RapidOCR`** đọc chữ bao bì (tự kích hoạt khi tiêu đề ngắn hoặc dài toàn spam) kết hợp tầng kiểm định **`Brand / SKU / Combo Verifier`** bắt tường minh các mẫu `combo 2`, `x2`, `set 3`, mã model và thương hiệu khác nhau.

### Câu 10: *Mô hình có chạy được trên hệ thống TMĐT hàng triệu sản phẩm theo thời gian thực không?*
> **Trả lời chuẩn:** Hoàn toàn khả thi theo kiến trúc 2 tầng tiêu chuẩn công nghiệp: Tầng 1 lưu sẵn vector CLIP/mCLIP 512 chiều vào cơ sở dữ liệu vector (FAISS/HNSW) để truy hồi Top-20 ứng viên trong vài mili-giây; Tầng 2 chạy `NAM-PM` xếp hạng lại với độ trễ chỉ `0,007 ms/cặp` trên GPU (Peak VRAM v2.5 chỉ `1,70 GB`).

### Câu 11 (Mới — v2.5): *Làm sao chứng minh bản NAM-PM v2.5 không học vẹt (overfitting) khi mở rộng dữ liệu Việt Nam?*
> **Trả lời chuẩn:** Nhóm kiểm định bằng 3 bài test độc lập nghiêm ngặt: (1) Tách theo `item_id` trên 1.489 SP Lazada VN → Unseen Test **AUC 0,9966, F1 0,9624**; (2) **LOCO (Leave-One-Category-Out)** bỏ hoàn toàn ngành `electronic` khỏi Train → v2.5 vẫn đạt **F1 = 0,9315** (v1 chỉ `0,8410`); (3) Bộ kiểm chứng **64 cặp thuộc 8 miền OOD hoàn toàn mới** (PC, Smartphone, Giày, Thực phẩm, TPCN, Xe máy, Văn phòng, Gia dụng) → v2.5 đạt **F1 = 0,9841, Precision = 100%, Sibling FPR = 0%**, so với v1 chỉ `F1 = 0,3243`. Đồng thời kích thước mạng giảm 8,1× (`1,13M → 139K` tham số).

### Câu 12 (Mới — v2.5): *Vòng lặp Tự học Liên tục (Continual Learning) làm sao không bị quên kiến thức cũ và đồng bộ giữa 4 máy?*
> **Trả lời chuẩn:** Khi cả 4 thành viên lướt Shopee/Lazada, dữ liệu được lưu vào SQLite `Live Data Lake` (bảo vệ nhãn người dùng không bị Teacher ghi đè). Cứ đủ **+8 cặp mới**, hệ thống huấn luyện ngầm trên bản sao độc lập (`copy.deepcopy`) pha trộn với **bộ đệm hồi tưởng T0** + chuẩn hóa **Diagonal Fisher EWC** và chỉ phê duyệt nâng cấp khi vượt qua **Holdout / Regression Gate**. Dữ liệu và trọng số mới tự động sao lưu **Pull–Merge–Push** không mất dữ liệu lên kho Hugging Face Dataset riêng tư (0 đồng), còn tiện ích Chrome tự dò địa chỉ máy chủ nhóm qua GitHub.
