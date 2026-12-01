# -*- coding: utf-8 -*-
"""
================================================================================
PHẦN MỀM GIẢ LẬP ĐIỀU TRA AN NINH & ĐẤU TRÍ HỎI CUNG BỊ CAN AI
(C500-SecInvest Simulator - Phiên bản Chuyên sâu Khối An ninh điều tra v6.0)
--------------------------------------------------------------------------------
Đơn vị áp dụng : Khoa An ninh điều tra - Học viện An ninh nhân dân (T01 / C500)
Tác giả thiết kế: Trung úy Phan Hải Long
Tính năng mới v6.0:
  1. Cửa sổ Đăng nhập Thông tin Học viên khi khởi động (Họ tên, Ngày sinh, Lớp, SBD).
  2. Động cơ NLP Nhận diện Từ khóa & Ý định Câu hỏi ĐTV (15 chủ đề x 7 câu = 105 Câu hỏi
     & Câu trả lời thực tế cho MỖI vụ án: nhân thân, gia đình, thời gian, nơi mua công cụ,
     đồng phạm, người giúp sức, động cơ vì tiền bạc / nợ nần / bị dụ dỗ / chống phá...).
  3. Kho Vật chứng mở rộng 10 Chứng cứ/vụ án (EV01 -> EV10) có Thanh cuộn (Scrollbar).
  4. Bảng Điều khiển Chiến thuật Hỏi cung mở rộng 12 Chiến thuật + Ngân hàng 105 câu hỏi.
  5. Phân hệ Quản trị & Thiết kế Kịch bản (Thêm/Sửa Ví dụ vụ án, Câu hỏi ĐTV, Từ khóa,
     Câu trả lời của Bị can, Vật chứng - Lưu trữ tự động ra tệp JSON).
  6. Lưu Kết quả Thực hành của Học viên & Xuất báo cáo Trình tự thực hành ra WORD (.doc)
     và EXCEL (.xls / .csv).
================================================================================
"""

import csv
import hashlib
import json
import os
import re
from datetime import datetime, timedelta
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext

CUSTOM_DB_FILE = "c500_custom_database_v6.json"


# ==============================================================================
# CƠ SỞ DỮ LIỆU GỐC: 04 NHÓM TỘI PHẠM THUỘC THẨM QUYỀN CƠ QUAN AN NINH ĐIỀU TRA
# ==============================================================================
SECURITY_CRIMES_DB = {
    "NHÓM 1: Các tội xâm phạm An ninh quốc gia (Chương XIII - BLHS: Điều 108 đến Điều 122)": {
        "Điều 108 - Tội phản bội Tổ quốc": {
            "suspect": "NGUYỄN TRỌNG ĐẠT (SN 1975 - Cựu chuyên viên nghiên cứu chiến lược)",
            "profile": "Có trình độ học vấn cao, từng đi tu nghiệp nước ngoài; do đầu tư tài chính thua lỗ nặng nên bị cơ quan tình báo nước ngoài móc nối, nhận 85.000 USD để cung cấp báo cáo chiến lược mật.",
            "must_prove": "Chứng minh chủ thể là công dân VN, hành vi câu kết với nước ngoài và nhận thức rõ hậu quả gây nguy hại cho độc lập, chủ quyền Tổ quốc.",
            "family_bg": "Đã kết hôn, vợ là giáo viên tiểu học, có 02 con (1 cháu đang du học tự túc tốn kém, 1 cháu học cấp 3); bố mẹ già đau yếu; đang nợ ngân hàng 2,4 tỷ đồng do đầu tư chứng khoán thua lỗ.",
            "crime_time": "Bắt đầu bị móc nối từ tháng 08/2025 trong chuyến hội thảo tại Singapore; giao tài liệu mật vào các ngày 12/11/2025, 05/01/2026 và 18/02/2026 vào khung giờ 23h00 - 01h00 sáng.",
            "tools_where": "Mua máy tính xách tay ThinkPad X1 và ổ cứng mã hóa phần cứng tại cửa hàng điện tử khu vực phố Thái Hà (Hà Nội) ngày 15/09/2025 với giá 38 triệu đồng bằng tiền mặt.",
            "accomplices": "Đầu mối tình báo nước ngoài mật danh 'Mr. Ken' (quốc tịch nước ngoài) trực tiếp chỉ đạo; người giúp sức chuyển tiền trung gian là chủ tiệm vàng ngầm tên Hùng tại quận Hoàn Kiếm.",
            "motive_excuse": "Ban đầu chỉ nghĩ là viết báo cáo phân tích học thuật, tư vấn chính sách vĩ mô để lấy tiền trả nợ ngân hàng và đóng học phí cho con, bị đối tượng nước ngoài gài bẫy từ từ.",
            "evidences": [
                ("EV01", "Tài liệu mật thu giữ trong ổ cứng mã hóa VeraCrypt (SHA-256) chứa bản báo cáo chiến lược gửi cho đầu mối nước ngoài"),
                ("EV02", "Nhật ký liên lạc qua hộp thư nặc danh (Dead-drop Email) nhận chỉ thị từ điệp viên nước ngoài"),
                ("EV03", "Sao kê dòng tiền 85.000 USD chuyển qua ngân hàng trung gian nước thứ ba dưới vỏ bọc phí tư vấn học thuật"),
                ("EV04", "Băng ghi âm, ghi hình trinh sát ngoại tuyến cuộc gặp bí mật với cơ quan đặc biệt nước ngoài")
            ]
        },
        "Điều 109 - Tội hoạt động nhằm lật đổ chính quyền nhân dân": {
            "suspect": "TRẦN ĐÌNH BÁCH (SN 1982 - Cầm đầu nhóm nội địa của tổ chức phản động lưu vong)",
            "profile": "Làm ăn kinh doanh thất bại, bất mãn cá nhân rồi bị tổ chức phản động ở nước ngoài dụ dỗ phong 'chức vụ ảo' và cấp 32.000 USDT để phát triển chân rết ngầm trong nước.",
            "must_prove": "Phân biệt rõ vai trò 'Người tổ chức, người xúi giục, người hoạt động đắc lực' (Khoản 1) hay 'Người tham gia' (Khoản 2); chứng minh mục đích chống chính quyền.",
            "family_bg": "Đã ly hôn năm 2023, sống cùng mẹ già 74 tuổi tại nhà thuê; kinh tế bấp bênh sau khi xưởng cơ khí phá sản năm 2024.",
            "crime_time": "Tham gia họp trực tuyến từ tháng 09/2025; thực hiện tuyển lựa thành viên và nhận tiền tài trợ từ tháng 10/2025 đến tháng 03/2026.",
            "tools_where": "Mua 03 điện thoại iPhone cũ và 10 SIM rác không chính chủ qua hội nhóm Facebook 'Chợ SIM Rác' vào tháng 10/2025 với tổng số tiền 14,5 triệu đồng.",
            "accomplices": "Nhận chỉ đạo từ đối tượng 'Hoàng Kỳ' ở hải ngoại; trong nước có 03 đồng phạm cấp dưới là Nguyễn Văn Tùng, Lê Văn Sỹ (giúp sức in tài liệu) và Trần Thị Nụ (giữ quỹ).",
            "motive_excuse": "Khai rằng tham gia chủ yếu để rút tiền tài trợ 32.000 USDT của tổ chức nước ngoài tiêu xài cá nhân và trả nợ xưởng cơ khí, chứ thực tâm biết rõ không thể lật đổ được chính quyền.",
            "evidences": [
                ("EV01", "Biên bản trích xuất RAM máy tính (SHA-256) đang mở phòng họp kín Signal với tổ chức phản động lưu vong"),
                ("EV02", "Bản Cương lĩnh, Điều lệ hoạt động và danh sách phân công 'chức vụ ngầm' thu giữ trong đám mây nội bộ"),
                ("EV03", "Sơ đồ truy vết 32.000 USDT từ quỹ tài trợ nước ngoài chuyển về ví lạnh của bị can để phát triển lực lượng"),
                ("EV04", "Lời khai và biên bản nhận dạng của 03 đối tượng đồng phạm cấp dưới đã thành khẩn khai báo")
            ]
        },
        "Điều 110 - Tội gián điệp": {
            "suspect": "LÝ VĂN MINH (SN 1979 - Hoạt động dưới vỏ bọc chuyên gia thương mại xuyên biên giới)",
            "profile": "Sử dụng kỹ thuật giấu tin Steganography và mật mã PGP để thu thập, cung cấp 12 tài liệu Bí mật nhà nước cho cơ quan tình báo nước ngoài lấy thù lao tiền mã hóa.",
            "must_prove": "Chứng minh hành vi hoạt động tình báo, thu thập, cung cấp tin tức, tài liệu thuộc Bí mật nhà nước / tài liệu khác để nước ngoài sử dụng chống Nhà nước Việt Nam.",
            "family_bg": "Vợ kinh doanh tự do tại khu vực cửa khẩu, có 02 con nhỏ; thường xuyên qua lại biên giới và có lối sống chi tiêu xa hoa vượt quá thu nhập hợp pháp.",
            "crime_time": "Bắt đầu thu thập tài liệu từ tháng 06/2025; truyền tin định kỳ vào tối Chủ nhật tuần thứ 2 hàng tháng lúc 22h30.",
            "tools_where": "Thiết bị USB giấu tin phần cứng và phần mềm PGP được đầu mối nước ngoài giao trực tiếp tại một khách sạn ở nước ngoài vào tháng 05/2025.",
            "accomplices": "Hoạt động đơn tuyến dưới sự điều khiển của Sỹ quan tình báo mật danh 'Lão Lâm'; lợi dụng 02 cán bộ văn thư thiếu cảnh giác để hỏi dò thông tin.",
            "motive_excuse": "Ngụy biện rằng các tài liệu thu thập chỉ là báo cáo khảo sát thị trường đầu tư thương mại biên giới để nhận hoa hồng môi giới thương mại.",
            "evidences": [
                ("EV01", "Thiết bị phần cứng giấu tin (Steganography USB) thu giữ quả tang kèm mã băm SHA-256 các tệp ảnh chứa tài liệu mật"),
                ("EV02", "Kết luận giám định độ Mật/Tối mật của cơ quan có thẩm quyền đối với 12 tài liệu thu giữ trên máy bị can"),
                ("EV03", "Lịch sử giải mã các phiên truyền tin mã hóa bất đối xứng PGP/GPG về máy chủ điều khiển ở nước ngoài"),
                ("EV04", "Tài liệu trinh sát kỹ thuật xác nhận phương thức thanh toán kinh phí hoạt động qua ví Monero (XMR) ẩn danh")
            ]
        },
        "Điều 111 - Tội xâm phạm an ninh lãnh thổ": {
            "suspect": "GIÀNG A SÍNH (SN 1986 - Đối tượng cầm đầu nhóm xâm nhập khu vực biên giới)",
            "profile": "Thông thuộc địa hình rừng núi biên giới, bị thế lực bên ngoài dùng tiền mua chuộc và trang bị công cụ để xâm nhập, làm sai lệch mốc giới quốc gia và gây mất ổn định biên giới.",
            "must_prove": "Chứng minh hành vi xâm nhập lãnh thổ, có hành động làm sai lệch đường biên giới hoặc hoạt động vũ trang nhằm chống chính quyền nhân dân tại khu vực biên giới.",
            "family_bg": "Làm nương rẫy tại xã biên giới, gia đình đông con (04 người con), thu nhập thấp, nhận thức pháp luật hạn chế.",
            "crime_time": "Đêm 14 rạng sáng ngày 15/02/2026 (từ 01h00 đến 04h30 sáng) lợi dụng sương mù dày đặc để xâm nhập.",
            "tools_where": "Thiết bị định vị Garmin, bộ đàm và công cụ cậy phá được đối tượng bên kia biên giới giao tại khu vực đường mòn mốc giới phụ 03 ngày trước khi thực hiện.",
            "accomplices": "Đi cùng 03 đối tượng người địa phương (Giàng A Páo, Vàng A Dê, Sùng A Chứ) được thuê với giá 15 triệu đồng/người.",
            "motive_excuse": "Khai vì gia đình nghèo túng, được người lạ bên kia biên giới hứa trả 50 triệu đồng nếu dẫn đường và dịch chuyển cột mốc nên làm vì tiền chứ không hiểu rõ âm mưu chính trị.",
            "evidences": [
                ("EV01", "Dữ liệu định vị vệ tinh GPS trích xuất từ thiết bị dẫn đường Garmin thu giữ của bị can tại hiện trường biên giới"),
                ("EV02", "Biên bản khám nghiệm hiện trường khu vực mốc biên giới và tang vật công cụ, vũ khí thu giữ"),
                ("EV03", "Nhật ký cuộc gọi vệ tinh Iridium liên lạc với đầu mối chỉ đạo bên kia biên giới"),
                ("EV04", "Lời khai của các đối tượng trong toán xâm nhập bị lực lượng An ninh và Biên phòng bắt giữ")
            ]
        },
        "Điều 112 - Tội bạo loạn": {
            "suspect": "PHẠM VĂN HƯNG (SN 1984 - Đối tượng kích động tụ tập đông người, tấn công trụ sở công quyền)",
            "profile": "Lợi dụng các vấn đề nhạy cảm về đền bù đất đai để nhận tiền từ tổ chức cực đoan, kích động quần chúng quá khích dùng bom xăng, hung khí tấn công trụ sở cơ quan nhà nước.",
            "must_prove": "Chứng minh hành vi hoạt động vũ trang hoặc dùng bạo lực có tổ chức; phân hóa rõ đối tượng cầm đầu, chỉ huy (Khoản 1) với người bị lôi kéo tham gia (Khoản 2).",
            "family_bg": "Lao động tự do, có 01 vợ và 02 con; từng có 01 tiền sự về hành vi gây rối trật tự công cộng năm 2022.",
            "crime_time": "Chuẩn bị công cụ từ ngày 10/01/2026; trực tiếp cầm loa kích động và tấn công trụ sở từ 08h30 đến 11h45 ngày 14/01/2026.",
            "tools_where": "Mua loa phóng thanh cầm tay tại chợ điện tử, mua 40 lít xăng tại cây xăng ven quốc lộ và vỏ chai bia tại đại lý phế liệu chiều ngày 12/01/2026.",
            "accomplices": "Nhận 60 triệu đồng từ tài khoản nặc danh ở nước ngoài; trực tiếp phân công 04 đối tượng thanh niên địa phương pha chế bom xăng và phát tiền 500.000đ/người cho đám đông.",
            "motive_excuse": "Chối rằng bản thân chỉ đi khiếu kiện đất đai bức xúc nhất thời và hùa theo đám đông quá khích chứ không có tổ chức hay mục đích chống chính quyền.",
            "evidences": [
                ("EV01", "Video livestream và siêu dữ liệu (EXIF Metadata, mã băm SHA-256) ghi cảnh bị can dùng loa cầm tay chỉ huy tấn công"),
                ("EV02", "Lịch sử nhóm chat kín Telegram/Zalo phân công chuẩn bị bom xăng, hung khí và chặn xe công vụ"),
                ("EV03", "Sao kê tài khoản nhận tiền tài trợ từ tổ chức cực đoan ở nước ngoài trước thời điểm xảy ra vụ việc 48 giờ"),
                ("EV04", "Kết luận giám định thiệt hại tài sản nhà nước và thương tích của cán bộ làm nhiệm vụ")
            ]
        },
        "Điều 113 - Tội khủng bố nhằm chống chính quyền nhân dân": {
            "suspect": "ĐẶNG QUỐC HUY (SN 1989 - Đối tượng chế tạo vật liệu nổ nhắm vào mục tiêu trọng điểm)",
            "profile": "Bị tiêm nhiễm tư tưởng cực đoan qua mạng và được hứa hẹn thưởng 50.000 USD cùng suất định cư nước ngoài nếu chế tạo, đặt bom tự chế gây tiếng vang tại công trình trọng điểm.",
            "must_prove": "Chứng minh mục đích 'nhằm chống chính quyền nhân dân' (khác với tội khủng bố thông thường tại Điều 299 BLHS); làm rõ nguồn gốc vật liệu nổ và âm mưu gây tiếng vang.",
            "family_bg": "Độc thân, sống khép kín tại phòng trọ thuê riêng, từng học trung cấp cơ khí điện tử nhưng bỏ dở; đang nợ tín dụng đen 180 triệu đồng.",
            "crime_time": "Đi khảo sát thực địa 04 lần vào các tối 02, 05, 09, 12/02/2026; bị bắt giữ khẩn cấp ngày 16/02/2026 trước giờ hành động 12 tiếng.",
            "tools_where": "Đặt mua linh kiện mạch điều khiển từ xa RF, pin và hóa chất tiền chất thuốc nổ qua 05 gian hàng khác nhau trên sàn thương mại điện tử bằng tên giả từ tháng 12/2025.",
            "accomplices": "Nhận bản vẽ kỹ thuật qua ứng dụng Session từ đối tượng 'Sói Độc' ở nước ngoài; có 01 đối tượng tên Khải giúp chở thùng hóa chất về phòng trọ.",
            "motive_excuse": "Khai vì nợ nần túng quẫn, bị đối tượng trên mạng dụ dỗ chỉ cần làm pháo khói gây chú ý để quay clip nhận tiền thưởng trả nợ, không định sát thương ai.",
            "evidences": [
                ("EV01", "Biên bản thu giữ bản vẽ sơ đồ mục tiêu và công thức chế tạo kíp nổ điều khiển từ xa trên máy tính bị can (SHA-256)"),
                ("EV02", "Kết luận giám định kỹ thuật hình sự đối với số thuốc nổ và kíp nổ thu giữ khi khám xét khẩn cấp"),
                ("EV03", "Dữ liệu khôi phục trên ứng dụng Session chứng minh bị can đã tuyên thệ gia nhập tổ chức khủng bố phản động"),
                ("EV04", "Dữ liệu camera nhận diện khuôn mặt AI ghi nhận bị can đi trinh sát thực địa quanh mục tiêu trọng điểm 04 lần")
            ]
        },
        "Điều 114 - Tội phá hoại cơ sở vật chất - kỹ thuật của nước CHXHCN Việt Nam": {
            "suspect": "VŨ ĐỨC THẮNG (SN 1981 - Kỹ sư vận hành hệ thống tự động hóa công nghiệp)",
            "profile": "Do bức xúc vì không được bổ nhiệm và cần tiền cờ bạc trực tuyến, đã nhận 25.000 USDT từ đối tượng nước ngoài để cắm thiết bị độc hại gây quá tải hệ thống điều khiển trạm biến áp.",
            "must_prove": "Chứng minh hành vi phá hoại trong lĩnh vực kinh tế, khoa học - kỹ thuật trọng điểm và nhận thức/mục đích chống chính quyền nhân dân.",
            "family_bg": "Có vợ làm kế toán và 01 con nhỏ; giấu gia đình tham gia cá độ bóng đá và tiền ảo dẫn đến nợ 900 triệu đồng.",
            "crime_time": "Lén cắm thiết bị phần cứng vào tủ PLC lúc 02h15 sáng ngày 20/01/2026 trong ca trực đêm một mình.",
            "tools_where": "Thiết bị vi điều khiển chứa mã độc được ngụy trang trong bộ chuyển đổi RS485 nhận qua bưu kiện chuyển phát nhanh quốc tế ngày 08/01/2026.",
            "accomplices": "Làm việc trực tiếp qua Telegram với tài khoản 'CyberGrid_X' ở nước ngoài; không có đồng phạm nội bộ trong trạm biến áp.",
            "motive_excuse": "Biện minh rằng chỉ cắm thiết bị đo kiểm tra xung nhiễu theo lời nhờ của một đối tác kỹ thuật để nhận tiền thù lao test thiết bị, tưởng chỉ gây ngắt mạch tạm thời vài phút.",
            "evidences": [
                ("EV01", "Nhật ký hệ thống điều khiển SCADA/ICS và mã băm SHA-256 đoạn mã lệnh gây quá tải hệ thống do tài khoản của bị can thực thi"),
                ("EV02", "Thiết bị phần cứng vi điều khiển lạ được bị can lén cắm vào tủ điều khiển trung tâm"),
                ("EV03", "Giao dịch nhận tiền mã hóa bất thường ngay sau khi sự cố kỹ thuật tại trạm biến áp xảy ra"),
                ("EV04", "Biên bản giám định kỹ thuật xác định nguyên nhân sự cố là do tác động cố ý của con người, không phải lỗi tự nhiên")
            ]
        },
        "Điều 115 - Tội phá hoại việc thực hiện các chính sách kinh tế - xã hội": {
            "suspect": "HOÀNG VĂN NAM (SN 1977 - Đối tượng vận hành Phone Farm tung tin đồn kích động rút tiền/đình công)",
            "profile": "Vận hành hệ thống Box Phone Farm 200 máy để nhận hợp đồng từ tổ chức chống đối, đồng loạt tung tin đồn thất thiệt về hệ thống ngân hàng và kích động công nhân đình công.",
            "must_prove": "Chứng minh hành vi cản trở, phá hoại việc thực hiện chính sách kinh tế - xã hội gắn liền với mục đích chống chính quyền nhân dân.",
            "family_bg": "Kinh doanh dịch vụ quảng cáo trực tuyến tự do, có vợ và 02 con; thuê căn hộ chung cư mini làm phòng máy.",
            "crime_time": "Chạy chiến dịch phát tán tự động từ 06h00 ngày 01/02/2026 đến 18h00 ngày 05/02/2026.",
            "tools_where": "Mua 10 bộ Box Phone Farm (mỗi bộ 20 bo mạch điện thoại) và phần mềm nuôi tài khoản tự động tại chợ linh kiện Thâm Quyến (đặt qua đầu nậu tại Lạng Sơn) tháng 11/2025 giá 160 triệu đồng.",
            "accomplices": "Nhận kịch bản bài viết và 12.000 USDT từ tổ chức ở nước ngoài; thuê 02 sinh viên làm thêm theo giờ (Lê Minh và Trần Khoa) để thay SIM và nạp proxy.",
            "motive_excuse": "Khai chỉ làm dịch vụ chạy tương tác, tăng view, đăng bài thuê kiếm tiền theo đơn đặt hàng như khách hàng thương mại bình thường, ai trả tiền cao thì chạy.",
            "evidences": [
                ("EV01", "Biên bản thu giữ hệ thống Box Phone Farm 200 máy và kịch bản tự động phát tán thông tin phá hoại chính sách kinh tế (SHA-256)"),
                ("EV02", "Tài liệu chỉ đạo chiến dịch truyền thông đen từ một tổ chức chống đối ở nước ngoài thu trên máy tính bị can"),
                ("EV03", "Báo cáo đánh giá thiệt hại, biến động kinh tế - xã hội tại địa bàn do hành vi của bị can gây ra"),
                ("EV04", "Sao kê dòng tiền thanh toán chi phí thuê máy chủ VPS và quảng cáo xuyên biên giới")
            ]
        },
        "Điều 116 - Tội phá hoại chính sách đoàn kết": {
            "suspect": "K'SOR Y BLƯ (SN 1985 - Đối tượng kích động chia rẽ dân tộc, tôn giáo, đòi ly khai tự trị)",
            "profile": "Bị các đối tượng phản động lưu vong dụ dỗ gửi tiền hàng tháng để cắt ghép video xuyên tạc chính sách dân tộc, tôn giáo, kích động chia rẽ khối đại đoàn kết toàn dân tộc.",
            "must_prove": "Chứng minh hành vi gây chia rẽ giữa các tầng lớp nhân dân, giữa các dân tộc, tôn giáo nhằm chống chính quyền nhân dân.",
            "family_bg": "Làm nông nghiệp, vợ làm rẫy, có 03 con nhỏ; kinh tế gia đình phụ thuộc nhiều vào nguồn tiền kiều hối bất minh do các đối tượng bên ngoài gửi về.",
            "crime_time": "Tổ chức các buổi tụ tập lén lút và phát tán tài liệu từ tháng 10/2025 đến tháng 02/2026.",
            "tools_where": "Sử dụng điện thoại Samsung Galaxy A54 và máy in màu Canon mua tại thị trấn huyện vào tháng 09/2025 bằng tiền do đầu mối bên ngoài gửi về.",
            "accomplices": "Nhận chỉ đạo trực tiếp qua Messenger từ đối tượng lưu vong 'Y Kông'; rủ rê 02 thanh niên trong buôn đi phát truyền đơn.",
            "motive_excuse": "Khai do nhẹ dạ cả tin, thấy người ở nước ngoài gửi cho mỗi tháng 10-15 triệu đồng nuôi con và hứa hẹn cho chức sắc nên nghe lời làm theo.",
            "evidences": [
                ("EV01", "Các tệp âm thanh, video cắt ghép xuyên tạc chính sách dân tộc, tôn giáo thu giữ trong điện thoại của bị can (SHA-256)"),
                ("EV02", "Nhật ký các buổi họp trực tuyến qua Messenger/WhatsApp nhận chỉ đạo từ tổ chức phản động lưu vong"),
                ("EV03", "Biên bản thu giữ các truyền đơn, biểu ngữ kêu gọi thành lập cái gọi là 'nhà nước tự trị'"),
                ("EV04", "Lời khai của các chức sắc, người có uy tín trong cộng đồng và những người dân từng bị bị can dụ dỗ, lôi kéo")
            ]
        },
        "Điều 117 - Tội làm, tàng trữ, phát tán hoặc tuyên truyền thông tin, tài liệu, vật phẩm nhằm chống Nhà nước CHXHCN Việt Nam": {
            "suspect": "LÊ MINH TRIẾT (SN 1990 - Quản trị viên kênh YouTube, Facebook, TikTok chống đối)",
            "profile": "Sử dụng công nghệ AI Deepfake, VPN và mạng xã hội xuyên biên giới để sản xuất, phát tán 45 video xuyên tạc, phỉ báng chính quyền nhân dân nhằm vừa chống phá vừa thu tiền quảng cáo/Donate.",
            "must_prove": "Làm rõ hành vi 'Làm', 'Tàng trữ', 'Phát tán' thông tin xuyên tạc, phỉ báng chính quyền; chứng minh MỤC ĐÍCH chống Nhà nước CHXHCN Việt Nam (phân biệt với Điều 331 BLHS).",
            "family_bg": "Chưa kết hôn, sống một mình tại căn hộ chung cư thuê ở quận Cầu Giấy; bố mẹ ở quê làm cán bộ hưu trí; không có nghề nghiệp ổn định ngoài việc làm kênh mạng xã hội.",
            "crime_time": "Lập hệ thống 04 kênh phản động từ tháng 04/2025; đăng tải trung bình 02 video/tuần vào khung giờ 20h00 tối từ tháng 05/2025 đến tháng 03/2026.",
            "tools_where": "Mua dàn máy tính PC Card đồ họa RTX 4080 (chuyên chạy AI Deepfake), micro thu âm Rode và gói VPN trả phí tại cửa hàng máy tính đường Lê Thanh Nghị tháng 04/2025 giá 65 triệu đồng.",
            "accomplices": "Nhận tài liệu thô và tiền Donate từ nhóm phản động ở hải ngoại qua PayPal/USDT; thuê 01 cộng tác viên giọng đọc AI và mua tài khoản quảng cáo từ đối tượng Nguyễn Hoàng trên Telegram.",
            "motive_excuse": "Khai rằng làm nội dung giật gân, cắt ghép chính trị chủ yếu để câu view bật kiếm tiền YouTube (3.000 USD/tháng) và nhận tiền Donate trang trải cuộc sống, hoặc cho rằng chỉ là 'phản biện xã hội'.",
            "evidences": [
                ("EV01", "Biên bản trích xuất trực tiếp phiên đăng nhập (Session Token) quản trị kênh Facebook/YouTube phản động trên máy tính đang mở bằng C500-Forensic HID (SHA-256)"),
                ("EV02", "Kết luận giám định tư pháp của Sở Thông tin & Truyền thông / Bộ TT&TT đối với 45 video, bài viết vi phạm"),
                ("EV03", "Dự án phần mềm dựng phim Premiere/CapCut và mô hình AI Deepfake còn lưu trong ổ cứng NVMe của bị can"),
                ("EV04", "Sao kê tài khoản nhận tiền bật kiếm tiền quảng cáo và tiền tài trợ (Donate) qua PayPal / USDT từ các phần tử chống đối")
            ]
        },
        "Điều 118 - Tội phá rối an ninh": {
            "suspect": "NGUYỄN VĂN CƯỜNG (SN 1987 - Đối tượng kích động gây rối, cản trở hoạt động cơ quan nhà nước)",
            "profile": "Nhận tiền tài trợ từ các phần tử chống đối để tụ tập, thuê người mang băng rôn, la hét, cản trở hoạt động bình thường của cơ quan công quyền nhằm chống chính quyền (chưa đến mức bạo loạn).",
            "must_prove": "Chứng minh hành vi kích động, lôi kéo, tụ tập nhiều người phá rối an ninh, cản trở hoạt động của cơ quan, tổ chức vì mục đích chống chính quyền nhân dân.",
            "family_bg": "Đã lập gia đình, vợ bán hàng tạp hóa, có 02 con; bản thân từng có 01 tiền sự về hành vi gây rối trật tự công cộng.",
            "crime_time": "Tổ chức tụ tập gây rối vào sáng ngày 19/01/2026 và ngày 03/02/2026 từ 07h30 đến 10h30.",
            "tools_where": "Đặt in băng rôn tại tiệm in quảng cáo nhỏ ở ngoại thành và mua 05 điện thoại giá rẻ để phát trực tiếp (livestream) tại cửa hàng điện thoại cũ.",
            "accomplices": "Nhận 45 triệu đồng từ đối tượng 'Chị Hằng' ở nước ngoài; giữ lại 20 triệu tiêu xài, còn 25 triệu dùng thuê 30 người nhẹ dạ với giá 500.000đ - 1.000.000đ/buổi.",
            "motive_excuse": "Khai vì hám lợi số tiền 20 triệu đồng chênh lệch tiền công tổ chức đi tụ tập quay clip gửi ra nước ngoài lĩnh thưởng.",
            "evidences": [
                ("EV01", "Dữ liệu trích xuất điện thoại (SHA-256) chứa kế hoạch phân công người quay phim, la hét, cản trở lực lượng chức năng"),
                ("EV02", "Băng ghi hình từ camera giám sát an ninh và camera gắn áo (Bodycam) của lực lượng làm nhiệm vụ tại hiện trường"),
                ("EV03", "Chứng cứ chuyển khoản chi trả 'tiền công' từ 500.000đ - 1.000.000đ/người cho những người tham gia tụ tập"),
                ("EV04", "Lời khai thừa nhận của các đối tượng tham gia cùng bị can Cường")
            ]
        },
        "Điều 119 - Tội chống phá trại giam": {
            "suspect": "TRƯƠNG VĂN HẢI (SN 1980 - Đối tượng cầm đầu kích động chống phá cơ sở giam giữ)",
            "profile": "Đối tượng có nhiều tiền án, tổ chức kích động can phạm nhân chống lại mệnh lệnh quản giáo, phá hủy cơ sở vật chất buồng giam nhằm chống chính quyền nhân dân.",
            "must_prove": "Chứng minh hành vi phá hủy cơ sở giam giữ, dùng vũ lực chống lại lực lượng bảo vệ trại giam với mục đích chống chính quyền nhân dân.",
            "family_bg": "Gia đình phức tạp, vợ đã bỏ đi, có 01 con đang ở với ông bà nội; từng có 02 tiền án.",
            "crime_time": "Khởi xướng và thực hiện vụ việc vào lúc 14h15 ngày 22/01/2026 tại khu vực phân trại.",
            "tools_where": "Tự mài các thanh sắt lấy từ vật dụng sinh hoạt trong buồng giam trong suốt 02 tuần trước khi gây án.",
            "accomplices": "Lôi kéo và đe dọa 04 can phạm nhân cùng buồng giam tham gia hò hét, đập phá cửa chắn.",
            "motive_excuse": "Khai do tâm lý bức xúc sinh hoạt nhất thời trong buồng giam chứ không thừa nhận có bàn bạc chống phá có tổ chức.",
            "evidences": [
                ("EV01", "Hệ thống dữ liệu camera giám sát buồng giam và khu vực phân trại đã được kiểm tra mã băm SHA-256"),
                ("EV02", "Biên bản khám nghiệm hiện trường, thu giữ các vật sắc nhọn tự chế và mật thư truyền tin giữa các buồng giam"),
                ("EV03", "Kết luận giám định thiệt hại tài sản cơ sở giam giữ và thương tích của cán bộ quản giáo"),
                ("EV04", "Lời khai của các can phạm nhân chứng kiến và bị bị can Hải đe dọa, ép buộc tham gia")
            ]
        },
        "Điều 120 - Tội tổ chức, ép buộc, xúi giục người khác trốn đi nước ngoài hoặc trốn ở lại nước ngoài nhằm chống chính quyền nhân dân": {
            "suspect": "LÊ VĂN TUẤN (SN 1988 - Đối tượng móc nối đường dây đưa người vượt biên theo chỉ đạo phản động)",
            "profile": "Sử dụng mạng Telegram ẩn danh ('Sói Biển') và ví USDT để nhận 15.000 USDT từ tổ chức phản động lưu vong, từ đó dụ dỗ, tổ chức đưa 06 người trốn ra nước ngoài tham gia trại huấn luyện chống phá.",
            "must_prove": "Chứng minh hành vi tổ chức, ép buộc, xúi giục trốn đi nước ngoài VÀ mục đích 'nhằm chống chính quyền nhân dân' (điểm khác biệt căn bản với Điều 348 BLHS).",
            "family_bg": "Vợ buôn bán hải sản nhỏ lẻ tại vùng biển, có 02 con nhỏ; bản thân từng chạy tàu cao tốc du lịch nhưng thất nghiệp từ cuối năm 2024, nợ tiền đóng tàu 350 triệu đồng.",
            "crime_time": "Bàn bạc trên Telegram từ đầu tháng 02/2026; tổ chức tập kết tại nhà nghỉ ven biển và đưa người vượt biên bằng tàu cao tốc lúc 23h45 đêm 10/03/2026.",
            "tools_where": "Thuê tàu cao tốc 2 máy Yamaha của ông Nguyễn Văn Bảy tại bến cá với giá 45 triệu đồng và mua bộ đàm hàng hải ICOM tại chợ đồ cũ Hải Phòng ngày 02/03/2026.",
            "accomplices": "Nhận lệnh và 15.000 USDT từ đối tượng 'A Long' (thuộc tổ chức phản động ở nước ngoài); thuê Trần Văn Kiên làm hoa tiêu dẫn đường biển với tiền công 15 triệu đồng.",
            "motive_excuse": "Khai rằng chỉ làm nghề dịch vụ đưa người vượt biên kiếm tiền trả nợ tiền tàu (giống môi giới xuất cảnh Điều 348), bị 'A Long' lừa là đưa người đi tìm việc làm lương cao chứ không biết sang đó để huấn luyện chống phá.",
            "evidences": [
                ("EV01", "Biên bản thu giữ RAM máy tính bằng thiết bị C500-Forensic HID (SHA-256) xác nhận phiên mở ví TronLink và Telegram 'Sói Biển'"),
                ("EV02", "Bản khôi phục tin nhắn đã xóa giữa Tuấn và đối tượng 'A Long' (thuộc tổ chức phản động ở nước ngoài) bàn về việc đưa 06 người sang trại huấn luyện"),
                ("EV03", "Sơ đồ truy vết dòng tiền 15.000 USDT quy đổi ra 127,5 triệu VNĐ thanh toán tiền thuê tàu cao tốc vượt biên đêm 10/03/2026"),
                ("EV04", "Tài liệu hướng dẫn 'cách khai báo gian dối để xin quy chế tị nạn chính trị' thu giữ trong hành lý của các đối tượng")
            ]
        },
        "Điều 121 - Tội trốn đi nước ngoài hoặc trốn ở lại nước ngoài nhằm chống chính quyền nhân dân": {
            "suspect": "NGUYỄN THỊ MAI (SN 1993 - Đối tượng vượt biên trái phép để gia nhập tổ chức chống đối)",
            "profile": "Sau khi có hành vi vi phạm pháp luật trong nước, bị các đối tượng trên mạng dụ dỗ trốn ra nước ngoài sẽ được lo giấy tờ tị nạn và trợ cấp 2.000 USD/tháng với điều kiện ký cam kết tham gia tổ chức phản động.",
            "must_prove": "Chứng minh hành vi trốn đi hoặc trốn ở lại nước ngoài gắn liền với mục đích tiếp tục hoạt động chống chính quyền nhân dân.",
            "family_bg": "Chưa lập gia đình, sống cùng bố mẹ tại quê; từng làm nhân viên văn phòng nhưng nghỉ việc do bị lôi kéo tham gia các hội nhóm kín trên mạng.",
            "crime_time": "Bắt xe khách lên khu vực biên giới ngày 08/03/2026 và tìm cách vượt biên qua đường mòn lúc 03h15 sáng ngày 09/03/2026.",
            "tools_where": "Sử dụng điện thoại iPhone 13 cá nhân cài ứng dụng bản đồ ngoại tuyến Maps.me và mang theo hồ sơ cam kết lưu trong thẻ nhớ MicroSD.",
            "accomplices": "Được đối tượng mật danh 'Hoa Hướng Dương' ở nước ngoài chuyển 20 triệu đồng chi phí đi đường và kết nối với người dẫn đường tên Sùng.",
            "motive_excuse": "Khai vì sợ bị xử lý hành vi vi phạm trước đó và nghe lời đường mật về cuộc sống sung sướng ở nước ngoài nên trốn đi tìm cơ hội đổi đời, còn tờ đơn gia nhập tổ chức chỉ chép theo mẫu họ gửi.",
            "evidences": [
                ("EV01", "Dữ liệu trích xuất điện thoại di động của bị can khi bị bắt giữ tại khu vực biên giới (SHA-256)"),
                ("EV02", "Đơn xin gia nhập tổ chức phản động ở nước ngoài và bản cam kết hoạt động chống phá do chính bị can soạn thảo trên máy"),
                ("EV03", "Lịch sử giao dịch nhận tiền hỗ trợ chi phí đường đi từ đầu mối nước ngoài"),
                ("EV04", "Biên bản bắt người phạm tội quả tang khi đang tìm cách vượt qua đường mòn biên giới")
            ]
        },
        "Điều 122 - Tội cấu kết với nước ngoài nhằm chống Nhà nước CHXHCN Việt Nam": {
            "suspect": "PHAN ĐÌNH KHÔI (SN 1978 - Đối tượng móc nối đa tuyến với các tổ chức phi chính phủ trá hình)",
            "profile": "Nhận tài trợ 65.000 USD dưới danh nghĩa dự án xã hội dân sự nhưng thực chất là cấu kết với các thế lực thù địch nước ngoài để thu thập, bịa đặt báo cáo xuyên tạc tình hình nhân quyền, tôn giáo.",
            "must_prove": "Chứng minh mối liên hệ cấu kết hai chiều (nhận chỉ đạo, nhận tiền, cung cấp báo cáo sai sự thật) nhằm chống Nhà nước CHXHCN Việt Nam.",
            "family_bg": "Trình độ cử nhân ngoại ngữ, vợ làm nhân viên y tế, có 02 con; mua nhà chung cư cao cấp từ nguồn tiền nhận tài trợ dự án trá hình.",
            "crime_time": "Thực hiện ký các hợp đồng tài trợ khống và gửi 09 bản báo cáo xuyên tạc từ tháng 03/2025 đến tháng 02/2026.",
            "tools_where": "Sử dụng máy tính MacBook Pro M2 mua tại cửa hàng ủy quyền đường Thái Hà và thuê hộp thư bảo mật ProtonMail trả phí bằng thẻ Visa ảo.",
            "accomplices": "Móc nối với 02 đại diện tổ chức ngoại vi ở nước ngoài ('David Trần' và 'Sarah Nguyễn'); thuê 03 cộng tác viên trong nước đi thu thập tin đồn thất thiệt với giá 3 triệu đồng/tin.",
            "motive_excuse": "Khai chỉ làm dự án khảo sát xã hội học độc lập để giải ngân nguồn vốn tài trợ nước ngoài lấy tiền chênh lệch nuôi gia đình, họ yêu cầu viết theo hướng tiêu cực thì mới duyệt giải ngân tiền.",
            "evidences": [
                ("EV01", "Hồ sơ các 'Báo cáo độc lập' chứa nội dung bịa đặt hoàn toàn gửi cho các tổ chức nước ngoài thu trên ổ cứng (SHA-256)"),
                ("EV02", "Hệ thống hợp đồng tài trợ khống dùng để hợp thức hóa nguồn tiền từ nước ngoài chuyển vào trong nước"),
                ("EV03", "Bản ghi âm các cuộc họp trực tuyến nhận kịch bản câu hỏi và chỉ đạo phát ngôn chống phá"),
                ("EV04", "Kết luận giám định của cơ quan chức năng về tính chất sai sự thật, xâm phạm lợi ích quốc gia của các báo cáo")
            ]
        }
    },

    "NHÓM 2: Các tội phạm về An toàn thông tin, Mạng máy tính, Viễn thông (Chương XXVI - BLHS: Điều 285 đến 291)": {
        "Điều 285 - Tội sản xuất, mua bán, trao tặng hoặc cung cấp thiết bị, phần mềm để sử dụng vào mục đích trái pháp luật": {
            "suspect": "ĐỖ HOÀNG ANH (SN 1998 - Lập trình viên viết mã độc gián điệp RAT & Công cụ rà quét hệ thống)",
            "profile": "Cử nhân CNTT, do hám lợi nhanh nên đã tự lập trình và rao bán trên Darkweb/Telegram bộ công cụ phần mềm gián điệp (Remote Access Trojan) chuyên đánh cắp dữ liệu hệ thống cơ quan nhà nước.",
            "must_prove": "Chứng minh phần mềm/thiết bị do bị can tạo ra hoặc mua bán có tính năng chuyên biệt để tấn công mạng, xâm nhập trái phép và thu lợi bất chính.",
            "family_bg": "Chưa kết hôn, sống cùng bố mẹ già ở tỉnh lẻ nhưng thuê chung cư tại Hà Nội; từng làm lập trình viên lương 18 triệu/tháng nhưng nghỉ việc để viết tool bán kiếm tiền nhanh.",
            "crime_time": "Viết mã nguồn từ tháng 07/2025; mở kênh Telegram rao bán và cung cấp bản quyền mã độc từ tháng 09/2025 đến tháng 03/2026.",
            "tools_where": "Thuê 04 máy chủ VPS ẩn danh tại Đông Âu qua cổng thanh toán tiền ảo CoinPayments và mua chứng chỉ số (Code Signing Certificate) chợ đen để qua mặt phần mềm diệt virus.",
            "accomplices": "Hợp tác với tài khoản 'DarkCoder_VN' (Lê Văn Phúc, SN 2000 - phụ trách chạy quảng cáo trên diễn đàn ngầm hưởng 20% hoa hồng) và bán cho 25 khách hàng.",
            "motive_excuse": "Khai chỉ viết phần mềm điều khiển máy tính từ xa (giống TeamViewer/AnyDesk) để quản trị hệ thống và kiểm thử bảo mật, khách mua về dùng vào việc gì thì bị can không kiểm soát được.",
            "evidences": [
                ("EV01", "Mã nguồn gốc (Source Code Git Repository) của phần mềm độc hại thu giữ trực tiếp trên máy trạm của bị can (SHA-256)"),
                ("EV02", "Kết luận giám định kỹ thuật số của Cục A05/Viện Khoa học hình sự khẳng định tính năng xâm nhập trái phép của phần mềm"),
                ("EV03", "Lịch sử giao dịch bán phần mềm cho 25 khách hàng trên Telegram và thu về 42.000 USDT"),
                ("EV04", "Nhật ký máy chủ điều khiển (C2 Server Log) lưu trữ trên VPS do bị can thuê")
            ]
        },
        "Điều 286 - Tội phát tán chương trình tin học gây hại cho hoạt động của mạng máy tính, mạng viễn thông, phương tiện điện tử": {
            "suspect": "VŨ MINH KHÔI (SN 1997 - Đối tượng phát tán mã độc tống tiền & xóa dữ liệu vào mạng doanh nghiệp trọng điểm)",
            "profile": "Sử dụng kỹ thuật giả mạo email công vụ (Spear Phishing) đính kèm tệp chứa mã độc Ransomware/Wiper phát tán vào mạng nội bộ Tổng công ty năng lượng trọng điểm, làm mã hóa 120 máy chủ.",
            "must_prove": "Chứng minh hành vi cố ý phát tán chương trình tin học gây hại; xác định số lượng phương tiện điện tử bị nhiễm và thiệt hại thực tế.",
            "family_bg": "Lập trình viên tự do, mới cưới vợ năm 2025, đang nợ tiền mua căn hộ trả góp 1,6 tỷ đồng.",
            "crime_time": "Phát tán loạt email giả mạo lúc 08h15 sáng thứ Hai ngày 19/01/2026; kích hoạt lệnh mã hóa dữ liệu lúc 02h00 sáng ngày 21/01/2026.",
            "tools_where": "Mua gói dịch vụ SMTP Relay gửi mail giả mạo tên miền và thuê bộ khung mã độc (Ransomware-as-a-Service) trên diễn đàn hacker Nga với giá 2.500 USDT ngày 05/01/2026.",
            "accomplices": "Chia sẻ 30% tiền chuộc cho nhóm vận hành hạ tầng mã độc trên Darkweb; nhờ bạn học là Nguyễn Tiến Đạt kiểm tra hộ lỗ hổng máy chủ mail.",
            "motive_excuse": "Khai do túng tiền trả nợ mua nhà nên bị nhóm hacker nước ngoài dụ dỗ chỉ cần gửi tệp đính kèm thử nghiệm độ an toàn hệ thống sẽ được chia tiền thưởng lớn.",
            "evidences": [
                ("EV01", "Mẫu tệp đính kèm chứa mã độc và kịch bản gửi email hàng loạt thu giữ trên máy tính bị can (SHA-256)"),
                ("EV02", "Nhật ký máy chủ Mail Gateway ghi nhận địa chỉ IP và chuỗi Header phát tán từ hạ tầng của bị can"),
                ("EV03", "Biên bản khám nghiệm hiện trường mạng và thống kê 120 máy chủ bị mã hóa, tê liệt hoạt động"),
                ("EV04", "Khóa giải mã (Decryption Private Key) và ví nhận tiền chuộc Bitcoin tìm thấy trong ổ cứng mã hóa của bị can")
            ]
        },
        "Điều 287 - Tội cản trở hoặc gây rối loạn hoạt động của mạng máy tính, mạng viễn thông, phương tiện điện tử": {
            "suspect": "NGUYỄN NHẬT MINH (SN 1996 - Đối tượng vận hành mạng lưới Botnet tấn công DDoS cổng thông tin)",
            "profile": "Điều khiển mạng lưới 40.000 thiết bị IoT bị nhiễm mã độc (Botnet) nhận tiền thuê để thực hiện các cuộc tấn công DDoS làm tê liệt Cổng thông tin điện tử và hệ thống dịch vụ công trong 14 giờ.",
            "must_prove": "Chứng minh hành vi ngăn chặn, làm tê liệt, gây rối loạn hoạt động của mạng máy tính, mạng viễn thông; xác định thời gian hệ thống ngưng trệ và thiệt hại.",
            "family_bg": "Sống cùng bố mẹ tại TP.HCM, làm nghề sửa chữa máy tính và kinh doanh linh kiện mạng; chưa có tiền án tiền sự.",
            "crime_time": "Thực hiện 03 đợt tấn công DDoS cường độ cao từ 09h00 đến 23h00 ngày 12/02/2026.",
            "tools_where": "Thuê máy chủ C2 (Command & Control) tại Hà Lan và mua quyền điều khiển cụm Botnet Mirai biến thể trên chợ đen Telegram tháng 12/2025 với giá 3.200 USDT.",
            "accomplices": "Nhận hợp đồng thuê tấn công mạng với giá 8.000 USDT từ tài khoản ẩn danh 'Shadow_V'; có đối tượng Trần Gia Huy giúp viết script tự động vượt tường lửa.",
            "motive_excuse": "Khai tưởng chỉ là hợp đồng 'Stress Test' (kiểm tra chịu tải hệ thống) do khách hàng thuê và trả tiền công 8.000 USDT, không nghĩ làm tê liệt hệ thống dịch vụ công lâu như vậy.",
            "evidences": [
                ("EV01", "Biên bản thu giữ trực tiếp phiên điều khiển máy chủ C2 Botnet trên màn hình máy tính bị can bằng thiết bị C500-Forensic HID (SHA-256)"),
                ("EV02", "Nhật ký tường lửa (Firewall Logs) tại Trung tâm dữ liệu bị tấn công trùng khớp 100% với tập lệnh phát đi từ máy bị can"),
                ("EV03", "Giao dịch nhận tiền thuê tấn công mạng qua ví tiền ảo Bitcoin/Monero"),
                ("EV04", "Văn bản thống kê thời gian gián đoạn hệ thống (14 giờ) và thiệt hại kinh tế - chính trị của cơ quan chủ quản")
            ]
        },
        "Điều 288 - Tội đưa hoặc sử dụng trái phép thông tin mạng máy tính, mạng viễn thông": {
            "suspect": "TRỊNH QUỐC BẢO (SN 1993 - Quản trị viên diễn đàn ngầm mua bán dữ liệu hạ tầng viễn thông)",
            "profile": "Lợi dụng quyền quản trị hệ thống để trích xuất, đăng tải và rao bán trái phép cơ sở dữ liệu định danh thuê bao viễn thông cùng sơ đồ cấu hình mạng lõi trên diễn đàn ngầm, thu lợi 450 triệu đồng.",
            "must_prove": "Chứng minh hành vi đưa lên mạng hoặc sử dụng trái phép thông tin trên mạng máy tính, mạng viễn thông không được phép; xác định số tiền thu lợi bất chính.",
            "family_bg": "Đã kết hôn, có 01 con nhỏ 2 tuổi; vợ đang thất nghiệp, chi phí sinh hoạt và chữa bệnh cho con cao.",
            "crime_time": "Trích xuất dữ liệu vào các ca trực đêm từ tháng 11/2025 đến tháng 02/2026 và rao bán trên diễn đàn RAID/Telegram.",
            "tools_where": "Sử dụng máy tính công vụ được cấp quyền truy cập VPN nội bộ và ổ cứng di động Samsung T7 SSD 2TB mua trên Shopee ngày 10/11/2025.",
            "accomplices": "Bán dữ liệu qua trung gian môi giới tên 'Kiên Data' (hưởng 15% hoa hồng) cho 14 đầu mối bên ngoài.",
            "motive_excuse": "Khai vì áp lực kinh tế gia đình, vợ thất nghiệp, con nhỏ ốm đau nên mới làm liều trích xuất dữ liệu bán kiếm tiền trang trải chứ không có ý định phá hoại hạ tầng.",
            "evidences": [
                ("EV01", "Biên bản thu giữ máy chủ VPS và cơ sở dữ liệu 500.000 bản ghi thuê bao viễn thông kèm mã băm SHA-256"),
                ("EV02", "Nhật ký truy cập trái phép (Access Logs) từ tài khoản quản trị của bị can vào kho dữ liệu mạng lõi"),
                ("EV03", "Lịch sử giao dịch nhận thanh toán 18.000 USDT từ các tài khoản mua dữ liệu trên diễn đàn ngầm"),
                ("EV04", "Kết luận giám định của Cục A05 về mức độ ảnh hưởng đến an toàn thông tin và trật tự quản lý viễn thông")
            ]
        },
        "Điều 289 - Tội xâm nhập trái phép vào mạng máy tính, mạng viễn thông hoặc phương tiện điện tử của người khác": {
            "suspect": "PHẠM GIA HUY (SN 1994 - Đối tượng khai thác lỗ hổng Zero-day xâm nhập máy chủ hạ tầng trọng yếu quốc gia)",
            "profile": "Sử dụng kỹ thuật SQL Injection và leo thang đặc quyền vượt tường lửa, xâm nhập trái phép hệ thống cơ sở dữ liệu cơ quan quản lý hạ tầng trọng yếu, tải trái phép 80 GB dữ liệu nội bộ để bán.",
            "must_prove": "Chứng minh hành vi cố ý vượt qua cảnh báo, mã truy cập, tường lửa để xâm nhập trái phép vào mạng máy tính liên quan an ninh quốc gia và lấy cắp dữ liệu.",
            "family_bg": "Độc thân, chuyên gia bảo mật tự do (Freelancer); đam mê tiền ảo và thua lỗ Future Margin 1,2 tỷ đồng.",
            "crime_time": "Rà quét lỗ hổng từ ngày 02/01/2026; xâm nhập thành công và cài Webshell tải dữ liệu từ 01h00 đến 04h30 sáng ngày 15/01/2026.",
            "tools_where": "Sử dụng máy trạm cài hệ điều hành Kali Linux, thuê mạng VPN Mullvad ẩn danh và công cụ Burp Suite Pro bản quyền mua bằng thẻ quốc tế.",
            "accomplices": "Được tài khoản 'Broker_007' trên diễn đàn ngầm đặt hàng danh sách mục tiêu và hứa trả 35.000 USDT nếu lấy được dữ liệu quy hoạch.",
            "motive_excuse": "Khai ban đầu chỉ rà quét tìm lỗ hổng bảo mật (Bug Bounty) để báo cho đơn vị quản trị nhận thưởng, nhưng khi thấy dữ liệu lớn và bị bên mua trả giá cao nên nảy sinh lòng tham.",
            "evidences": [
                ("EV01", "Lịch sử các tập lệnh rà quét, khai thác lỗ hổng (Nmap, Metasploit, SQLMap) còn lưu trong Bash History máy bị can (SHA-256)"),
                ("EV02", "80 GB dữ liệu quy hoạch nội bộ thu giữ nguyên vẹn trên ổ cứng di động của bị can"),
                ("EV03", "Nhật ký truy cập máy chủ (Web Server Access Logs) ghi nhận mã độc Webshell do bị can cài cắm"),
                ("EV04", "Kết luận giám định an toàn thông tin của Cục A05 về phương thức xâm nhập trái phép và mức độ thiệt hại")
            ]
        },
        "Điều 290 - Tội sử dụng mạng máy tính, mạng viễn thông, phương tiện điện tử thực hiện hành vi chiếm đoạt tài sản": {
            "suspect": "LÊ HOÀNG NAM (SN 1991 - Cầm đầu nhóm tấn công hệ thống thanh toán xuyên biên giới)",
            "profile": "Sử dụng mã độc chiếm quyền điều khiển phiên giao dịch điện tử và giả mạo chứng từ thanh toán quốc tế để rút trái phép 3,8 tỷ đồng từ tài khoản tổ chức kinh tế nhà nước.",
            "must_prove": "Chứng minh thủ đoạn sử dụng mạng máy tính, phương tiện điện tử can thiệp dữ liệu, truy cập trái phép hệ thống tài chính để chiếm đoạt tài sản.",
            "family_bg": "Đã ly hôn, có 01 con gửi ông bà ngoại nuôi; bản thân sống tại căn hộ thuê cao cấp và nghiện trò chơi có thưởng trên mạng.",
            "crime_time": "Cài mã độc theo dõi từ tháng 12/2025; thực hiện lệnh chuyển tiền chiếm đoạt lúc 16h40 chiều thứ Sáu ngày 06/02/2026 (sát giờ nghỉ giao dịch cuối tuần).",
            "tools_where": "Mua bộ công cụ Phishing/Session Hijacking và 12 bộ tài khoản ngân hàng doanh nghiệp 'ma' từ đối tượng Hùng ở Campuchia với giá 180 triệu đồng.",
            "accomplices": "Có 02 đồng phạm giúp sức trong nước là Đặng Văn Kiên (rút tiền mặt/mua USDT) và Võ Thị Thảo (giả giọng nhân viên ngân hàng xác thực OTP).",
            "motive_excuse": "Khai mình chỉ là khâu trung gian nhận lệnh chuyển tiền thuê hưởng 10% hoa hồng chứ phần mềm chiếm quyền điều khiển là do ông chủ ở nước ngoài vận hành.",
            "evidences": [
                ("EV01", "Dữ liệu trích xuất RAM máy trạm của bị can đang mở công cụ tiêm lệnh giao dịch giả mạo (SHA-256)"),
                ("EV02", "Biên bản đối soát nhật ký giao dịch điện tử của Ngân hàng xác nhận lệnh chuyển tiền bị can thiệp trái phép"),
                ("EV03", "Sơ đồ truy vết dòng tiền 3,8 tỷ đồng chia nhỏ qua 12 tài khoản trung gian và quy đổi sang Bitcoin"),
                ("EV04", "Lời khai của các đối tượng cho thuê tài khoản ngân hàng và rửa tiền trong đường dây")
            ]
        },
        "Điều 291 - Tội thu thập, tàng trữ, trao đổi, mua bán, công khai hóa trái phép thông tin về tài khoản ngân hàng": {
            "suspect": "LÊ BẢO LONG (SN 1995 - Đối tượng thu thập, mua bán 150.000 thông tin tài khoản ngân hàng phục vụ rửa tiền)",
            "profile": "Thu thập, tàng trữ và rao bán trái phép 150.000 bản ghi thông tin tài khoản ngân hàng kèm dữ liệu eKYC cho các đường dây lừa đảo và tài trợ ngầm xuyên biên giới, thu lợi 680 triệu đồng.",
            "must_prove": "Chứng minh số lượng thông tin tài khoản ngân hàng bị thu thập, tàng trữ, mua bán trái phép (từ 20 tài khoản trở lên) và số tiền thu lợi bất chính.",
            "family_bg": "Cựu nhân viên cộng tác viên tín dụng tiêu dùng, chưa lập gia đình, đang nuôi em gái học đại học và trả nợ viện phí cho bố.",
            "crime_time": "Thu gom dữ liệu và mở đại lý thu mua tài khoản từ tháng 08/2025 đến tháng 03/2026.",
            "tools_where": "Mua phần mềm lọc dữ liệu khách hàng tự động và thuê 02 máy chủ lưu trữ đám mây Mega.nz dung lượng lớn; thu gom tài khoản từ học sinh, công nhân giá 500.000đ/tài khoản.",
            "accomplices": "Có 04 chân rết cấp dưới chuyên đi dụ dỗ sinh viên, công nhân mở tài khoản ngân hàng kèm quay video khuôn mặt eKYC rồi bán lại cho Long giá 1,2 triệu đồng/bộ.",
            "motive_excuse": "Khai chỉ mua bán thông tin dữ liệu khách hàng thông thường để chạy quảng cáo tài chính, bất động sản và cho thuê tài khoản nhận tiền game, không biết khách mua dùng để rửa tiền.",
            "evidences": [
                ("EV01", "Cơ sở dữ liệu 150.000 bản ghi thông tin tài khoản ngân hàng thu giữ trên ổ cứng bị can (SHA-256)"),
                ("EV02", "Lịch sử giao dịch rao bán dữ liệu tài khoản ngân hàng qua các nhóm kín Telegram"),
                ("EV03", "Sơ đồ dòng tiền thu lợi bất chính 680 triệu đồng quy đổi qua sàn giao dịch tiền mã hóa P2P"),
                ("EV04", "Biên bản đối chiếu xác nhận của các Ngân hàng thương mại về tính xác thực của các tài khoản bị xâm phạm")
            ]
        }
    },

    "NHÓM 3: Các tội phạm đặc thù khác thuộc thẩm quyền Cơ quan An ninh điều tra theo luật định": {
        "Điều 207 - Tội làm, tàng trữ, vận chuyển, lưu hành tiền giả": {
            "suspect": "TRẦN VĂN BÌNH (SN 1983 - Cầm đầu đường dây vận chuyển, tiêu thụ tiền giả Polymer xuyên biên giới)",
            "profile": "Do làm ăn thua lỗ vỡ nợ, đã móc nối với xưởng in tiền giả bên kia biên giới, vận chuyển 1,2 tỷ đồng tiền giả mệnh giá 500.000đ qua đường tiểu ngạch về nội địa, bán tỷ lệ '1 thật lấy 4 giả'.",
            "must_prove": "Chứng minh bị can BIẾT RÕ đó là tiền giả nhưng vẫn tàng trữ, vận chuyển, lưu hành; xác định tổng giá trị số tiền giả tương ứng mệnh giá tiền thật để định khung hình phạt.",
            "family_bg": "Vợ bỏ đi do Bình vỡ nợ buôn gỗ 1,8 tỷ đồng; đang nuôi 02 con nhỏ và mẹ già tại quê; từng có 01 tiền án về tội Đánh bạc năm 2019.",
            "crime_time": "Nhận 1,2 tỷ tiền giả tại khu vực đường mòn biên giới lúc 04h00 sáng ngày 18/02/2026 và vận chuyển về Hà Nội tiêu thụ ngày 20/02/2026.",
            "tools_where": "Sử dụng xe ô tô bán tải Ford Ranger độ thêm vách ngăn bí mật dưới thùng xe tại một gara ở Bắc Giang và dùng đèn cực tím UV soi thử tiền giả.",
            "accomplices": "Mua tiền giả từ đầu nậu tên 'A Tài' bên kia biên giới với giá 250 triệu tiền thật lấy 1,2 tỷ tiền giả; giao cho 02 đại lý cấp dưới là Nguyễn Văn Lộc và Hoàng Thị Tuyết đi tiêu thụ.",
            "motive_excuse": "Lúc đầu quanh co khai rằng chỉ nhận chở thuê các thùng hàng đóng kín với tiền công 20 triệu đồng chứ không biết bên trong bọc nilon đen là tiền Polymer giả.",
            "evidences": [
                ("EV01", "Biên bản bắt người phạm tội quả tang, thu giữ 1,2 tỷ đồng tiền Polymer giả mệnh giá 500.000đ có trùng sê-ri"),
                ("EV02", "Kết luận giám định của Ngân hàng Nhà nước / Viện Khoa học hình sự khẳng định 100% số tiền thu giữ là tiền giả"),
                ("EV03", "Dữ liệu trích xuất điện thoại (SHA-256) chứa danh sách các điểm giao nhận tiền giả qua dịch vụ chuyển phát nhanh ẩn danh"),
                ("EV04", "Sơ đồ truy vết dòng tiền thanh toán mua tiền giả qua tài khoản ngân hàng không chính chủ và ví USDT")
            ]
        },
        "Điều 165 - Tội xâm phạm quyền bình đẳng của phụ nữ (Trường hợp đặc thù thuộc thẩm quyền ANĐT)": {
            "suspect": "HOÀNG VĂN TÙNG (SN 1976 - Đối tượng lợi dụng hủ tục, tà đạo cực đoan để xâm phạm quyền chính trị, xã hội của phụ nữ)",
            "profile": "Lợi dụng tổ chức tà đạo bất hợp pháp và nhận tiền tài trợ từ bên ngoài để dùng vũ lực, đe dọa tinh thần ngăn cản phụ nữ dân tộc thiểu số tham gia bầu cử, công tác chính quyền cơ sở.",
            "must_prove": "Chứng minh hành vi dùng vũ lực hoặc thủ đoạn nghiêm trọng khác cản trở phụ nữ tham gia hoạt động chính trị, kinh tế, văn hóa, xã hội gây phức tạp an ninh nông thôn.",
            "family_bg": "Làm nghề thầy cúng tự phong tại địa phương, có vợ và 03 con; có uy tín cực đoan đối với một nhóm hộ dân nhẹ dạ trong thôn bản.",
            "crime_time": "Tổ chức các buổi tụ tập tuyên truyền cấm đoán và đe dọa cán bộ nữ từ tháng 11/2025 đến tháng 02/2026.",
            "tools_where": "Sử dụng loa kéo di động, điện thoại thông minh và các tài liệu in ấn lén lút do đối tượng bên ngoài gửi về qua xe khách.",
            "accomplices": "Nhận 35 triệu đồng từ đối tượng cầm đầu tà đạo ở bên ngoài; chỉ đạo 02 thanh niên trong thôn đi canh gác, chặn đường không cho phụ nữ đến nhà văn hóa xã.",
            "motive_excuse": "Khai chỉ làm theo phong tục truyền thống cũ của dòng họ và lời dạy của đạo lý riêng chứ không nghĩ việc cấm phụ nữ đi họp, đi bầu cử là phạm tội hình sự.",
            "evidences": [
                ("EV01", "Các bản ghi âm, video cuộc họp tuyên truyền quy ước cấm đoán trái pháp luật thu giữ trên thiết bị của bị can (SHA-256)"),
                ("EV02", "Đơn tố giác và biên bản lấy lời khai của các nạn nhân nữ bị đe dọa, hành hung, ép bỏ công tác tại thôn/bản"),
                ("EV03", "Tài liệu chỉ đạo từ tổ chức tà đạo bất hợp pháp bên ngoài nhằm vô hiệu hóa đội ngũ cán bộ nữ cơ sở"),
                ("EV04", "Biên bản xác minh của chính quyền địa phương và Hội Liên hiệp Phụ nữ về hậu quả nghiêm trọng đối với an ninh chính trị cơ sở")
            ]
        },
        "Điều 299 & 300 - Tội khủng bố & Tội tài trợ khủng bố": {
            "suspect": "NGUYỄN ĐÌNH THÁI (SN 1982 - Đối tượng huy động tài chính ngầm và chuẩn bị công cụ gây nổ nơi công cộng)",
            "profile": "Lập quỹ từ thiện trá hình trên mạng để quyên góp, trích 40.000 USD chuyển cho tổ chức khủng bố quốc tế và giữ lại một phần tiêu xài, đồng thời khảo sát gây nổ tại nhà ga.",
            "must_prove": "Chứng minh hành vi xâm phạm tính mạng, tài sản nhằm gây hoảng loạn trong công chúng (Điều 299) và hành vi huy động, hỗ trợ tiền, tài sản cho tổ chức khủng bố (Điều 300).",
            "family_bg": "Kinh doanh tự do, từng đi lao động tại nước ngoài 5 năm về nước; gia đình có vợ và 01 con nhỏ.",
            "crime_time": "Mở tài khoản kêu gọi quyên góp từ tháng 09/2025; thực hiện 04 lệnh chuyển USDT tài trợ khủng bố vào tháng 01 và 02/2026.",
            "tools_where": "Mua ví lạnh Trezor Model T tại cửa hàng phụ kiện công nghệ quận 1 và mua hóa chất tiền chất tại chợ Kim Biên ngày 10/02/2026.",
            "accomplices": "Liên lạc với đầu mối khủng bố quốc tế qua ứng dụng Threema; nhờ em họ là Nguyễn Văn Bình đứng tên 02 tài khoản ngân hàng nhận tiền quyên góp.",
            "motive_excuse": "Khai rằng chỉ lập quỹ quyên góp từ thiện nhân đạo giúp đỡ người tị nạn và chuyển tiền theo địa chỉ ví được cung cấp, đồng thời giữ lại 15% tiền hoa hồng tiêu xài.",
            "evidences": [
                ("EV01", "Biên bản thu giữ ví lạnh Trezor và lịch sử chuyển 40.000 USDT đến địa chỉ ví thuộc danh sách đen khủng bố quốc tế (SHA-256)"),
                ("EV02", "Bản kế hoạch khảo sát hệ thống thông gió nhà ga và hóa chất tiền chất thuốc nổ thu giữ tại nơi ở của bị can"),
                ("EV03", "Tài liệu tương trợ tư pháp hình sự quốc tế xác nhận tổ chức nhận tiền là tổ chức khủng bố"),
                ("EV04", "Băng ghi hình camera an ninh ghi nhận bị can thực hiện các giao dịch chuyển tiền mặt sang tiền mã hóa")
            ]
        },
        "Điều 304 - Tội chế tạo, tàng trữ, vận chuyển, sử dụng, mua bán trái phép vũ khí quân dụng": {
            "suspect": "VƯƠNG VĂN SƠN (SN 1985 - Cầm đầu đường dây mua bán, vận chuyển vũ khí quân dụng qua biên giới)",
            "profile": "Vì siêu lợi nhuận (mua 1 bán 3), đã móc nối với các đối tượng bên kia biên giới mua, tháo rời và vận chuyển trái phép 06 khẩu súng ngắn K54, 02 súng AK-47 cùng 450 viên đạn quân dụng.",
            "must_prove": "Chứng minh vũ khí thu giữ thuộc danh mục Vũ khí quân dụng qua Kết luận giám định kỹ thuật hình sự; làm rõ hành vi mua bán, vận chuyển trái phép.",
            "family_bg": "Chủ nhà xe tải chở nông sản tuyến biên giới, có vợ và 02 con; đang nợ tiền vay mua xe tải 800 triệu đồng.",
            "crime_time": "Nhận hàng tại bãi tập kết biên giới lúc 21h00 ngày 24/02/2026 và bị bắt quả tang trên quốc lộ lúc 03h30 sáng ngày 25/02/2026.",
            "tools_where": "Hàn gia cố khoang bí mật dưới gầm thùng xe tải tại xưởng cơ khí của người quen và mua giấy bạc chống tia X-quang để bọc các chi tiết súng tháo rời.",
            "accomplices": "Mua súng từ đối tượng 'A Pảo' bên kia biên giới giá 180 triệu đồng; thuê phụ xe là Lê Văn Mạnh đi cùng cảnh giới với tiền công 10 triệu đồng/chuyến.",
            "motive_excuse": "Khai do cước vận tải nông sản ế ẩm, bị chủ hàng bên kia biên giới dụ dỗ trả 60 triệu đồng nếu chở trót lọt thùng linh kiện cơ khí về xuôi.",
            "evidences": [
                ("EV01", "Biên bản bắt người phạm tội quả tang và thu giữ 08 khẩu súng cùng 450 viên đạn trong khoang bí mật của xe tải"),
                ("EV02", "Kết luận giám định của Viện Khoa học hình sự Bộ Công an khẳng định toàn bộ súng, đạn thu giữ là vũ khí quân dụng"),
                ("EV03", "Dữ liệu trích xuất điện thoại (SHA-256) chứa hình ảnh, video thử súng và thỏa thuận giá cả bằng tiếng lóng"),
                ("EV04", "Dấu vết đường vân (vân tay) và ADN của bị can Sơn thu giữ trực tiếp trên hộp tiếp đạn và thân súng")
            ]
        },
        "Điều 305 - Tội chế tạo, tàng trữ, vận chuyển, mua bán trái phép vật liệu nổ": {
            "suspect": "ĐẶNG VĂN LỘC (SN 1979 - Đối tượng tàng trữ, vận chuyển trái phép 250kg thuốc nổ TNT & kíp nổ điện)",
            "profile": "Thu gom trái phép 250kg thuốc nổ TNT, 500 kíp nổ điện và 300m dây cháy chậm cất giấu tại kho hàng gần khu dân cư để bán lẻ kiếm lời bất chính.",
            "must_prove": "Chứng minh chủng loại, khối lượng thuốc nổ, phụ kiện nổ qua giám định kỹ thuật hình sự; làm rõ nguồn gốc và mạng lưới tiêu thụ.",
            "family_bg": "Kinh doanh vật liệu xây dựng nhỏ lẻ, vợ làm nội trợ, có 03 con; kinh tế gia đình khó khăn sau khi đầu tư bãi đá thua lỗ.",
            "crime_time": "Thu gom từ tháng 11/2025 đến tháng 02/2026; bị bắt quả tang khi đang xuất kho giao 50kg thuốc nổ lúc 20h15 ngày 26/02/2026.",
            "tools_where": "Mua cân bàn điện tử, máy hàn túi nilon chống ẩm và bao tải phân bón cũ để ngụy trang các bánh thuốc nổ TNT.",
            "accomplices": "Mua gom từ đối tượng 'Tư Hổ' và bán lại cho các chủ tàu đánh cá trái phép / bãi khai thác đá thổ phỉ; có tài xế Nguyễn Văn Tỵ giúp chở hàng.",
            "motive_excuse": "Khai chỉ mua thuốc nổ trôi nổi về bán lại kiếm lời vài trăm nghìn đồng mỗi cân để nuôi vợ con, không có mục đích khủng bố hay phá hoại.",
            "evidences": [
                ("EV01", "Biên bản khám xét khẩn cấp kho hàng, thu giữ và niêm phong 250kg thuốc nổ TNT cùng 500 kíp nổ điện"),
                ("EV02", "Kết luận giám định hóa học - kỹ thuật hình sự xác định chính xác khối lượng và tính năng gây nổ của tang vật"),
                ("EV03", "Sổ tay ghi chép mật mã giao nhận hàng và dữ liệu tin nhắn Zalo đã khôi phục trên máy bị can (SHA-256)"),
                ("EV04", "Lời khai nhận tội của tài xế vận chuyển và đối tượng mua vật liệu nổ bị bắt giữ trong chuyên án")
            ]
        },
        "Điều 337 - Tội cố ý làm lộ bí mật nhà nước; tội chiếm đoạt, mua bán hoặc tiêu hủy vật, tài liệu bí mật nhà nước": {
            "suspect": "LÊ VĂN ĐỨC (SN 1984 - Cán bộ có quyền tiếp cận tài liệu mật nhưng tự ý chụp ảnh gửi ra ngoài)",
            "profile": "Vì động cơ vụ lợi cá nhân 500 triệu đồng để trả nợ tiền đầu tư đất và thiếu ý thức kỷ luật bảo mật, đã dùng điện thoại chụp lén 08 văn bản đóng dấu 'Tối mật' gửi cho doanh nghiệp có yếu tố nước ngoài.",
            "must_prove": "Chứng minh tài liệu bị lộ thuộc danh mục Bí mật nhà nước (Mật, Tối mật, Tuyệt mật theo Luật Bảo vệ BMNN 2018) và lỗi cố ý của người phạm tội.",
            "family_bg": "Trình độ thạc sĩ, công tác lâu năm, vợ là viên chức, có 02 con; do đầu tư đất nền ngoại thành bị đóng băng nên phải vay nóng bên ngoài 600 triệu đồng.",
            "crime_time": "Chụp lén tài liệu trong phòng làm việc lúc 12h15 trưa (giờ nghỉ trưa) các ngày 14/01/2026 và 02/02/2026 rồi gửi qua ứng dụng Viber.",
            "tools_where": "Sử dụng điện thoại iPhone 15 Pro Max cá nhân đã tắt âm chụp ảnh và cài ứng dụng ẩn ảnh Calculator Vault.",
            "accomplices": "Gửi tài liệu cho Trần Quốc Tuấn (Giám đốc công ty tư vấn đầu tư có vốn nước ngoài) và nhận 500 triệu đồng chuyển vào tài khoản của em vợ là Nguyễn Thị Hoa.",
            "motive_excuse": "Khai rằng chỉ cho người quen xem trước thông tin quy hoạch, chủ trương để họ chuẩn bị hồ sơ dự thầu, hoàn toàn vì nể nang và cần tiền trả nợ chứ không nhằm chống phá Nhà nước.",
            "evidences": [
                ("EV01", "Hình ảnh nguyên gốc các văn bản đóng dấu 'TỐI MẬT' còn lưu trong phân vùng bộ nhớ ẩn của điện thoại bị can kèm mã băm SHA-256"),
                ("EV02", "Quyết định xác định độ mật và Kết luận giám định tài liệu Bí mật nhà nước của cơ quan có thẩm quyền"),
                ("EV03", "Nhật ký kết nối mạng và lịch sử truyền tệp tin từ điện thoại bị can sang tài khoản của đối tượng thụ hưởng"),
                ("EV04", "Sao kê khoản tiền 'cảm ơn' 500 triệu đồng chuyển vào tài khoản người thân của bị can ngay sau khi gửi tài liệu")
            ]
        },
        "Điều 338 - Tội vô ý làm lộ bí mật nhà nước; tội làm mất vật, tài liệu bí mật nhà nước": {
            "suspect": "NGUYỄN MẠNH HÀ (SN 1986 - Chuyên viên tự ý mang tài liệu Mật về nhà soạn thảo trên máy tính kết nối Internet)",
            "profile": "Vi phạm nghiêm trọng quy chế bảo mật: tự ý sao chép 05 văn bản đóng dấu 'Mật' và 'Tối mật' vào USB cá nhân mang về cắm vào máy tính gia đình có kết nối Internet bị nhiễm mã độc APT làm lộ tài liệu.",
            "must_prove": "Chứng minh lỗi VÔ Ý (do quá tự tin hoặc cẩu thả vi phạm quy định bảo mật, phân biệt với lỗi cố ý tại Điều 337); chứng minh hậu quả tài liệu Bí mật nhà nước đã bị lộ.",
            "family_bg": "Nhân thân tốt, chưa có tiền án tiền sự, vợ làm giáo viên, có 02 con nhỏ; do áp lực tiến độ báo cáo và phải về sớm đón con ốm nên mang việc về nhà làm.",
            "crime_time": "Cắm USB sao chép tài liệu lúc 17h45 ngày 05/02/2026 và cắm vào máy tính cá nhân tại nhà riêng lúc 21h00 cùng ngày.",
            "tools_where": "Sử dụng USB Kingston 64GB không mã hóa mua tại nhà sách và máy tính để bàn tại nhà riêng dùng chung với con trai (máy bị nhiễm trojan do tải phần mềm bẻ khóa).",
            "accomplices": "Không có đồng phạm; hoàn toàn do lỗi chủ quan cẩu thả cá nhân bị nhóm tin tặc APT lợi dụng.",
            "motive_excuse": "Thành khẩn nhận lỗi do chủ quan, cẩu thả, muốn kịp tiến độ công việc giao sáng hôm sau và bận chăm con ốm nên vi phạm quy chế bảo mật, hoàn toàn không nhận một đồng lợi ích nào.",
            "evidences": [
                ("EV01", "Biên bản kiểm tra và thu giữ máy tính cá nhân của bị can phát hiện mã độc APT đã tự động tải 05 tệp tài liệu Mật lên máy chủ nước ngoài (SHA-256)"),
                ("EV02", "Kết luận giám định độ mật của cơ quan có thẩm quyền đối với 05 văn bản bị lộ lọt"),
                ("EV03", "Sổ quản lý tài liệu mật và dữ liệu camera cơ quan ghi nhận bị can tự ý mang hồ sơ mật ra khỏi phòng làm việc"),
                ("EV04", "Bản tường trình và lời khai xác nhận của cán bộ văn thư, bảo mật tại đơn vị")
            ]
        },
        "Điều 341 - Tội làm giả con dấu, tài liệu của cơ quan, tổ chức; sử dụng con dấu, tài liệu giả": {
            "suspect": "NGUYỄN HỮU PHƯỚC (SN 1980 - Chế tạo con dấu giả của cơ quan nhà nước, hộ chiếu giả)",
            "profile": "Sử dụng máy khắc laser CNC độ chính xác cao và phôi giấy tờ nhập lậu để làm giả Căn cước, Hộ chiếu, Giấy giới thiệu cơ quan Nhà nước bán giá 15-30 triệu đồng/bộ cho các đối tượng vi phạm.",
            "must_prove": "Chứng minh hành vi làm giả hoặc sử dụng con dấu, tài liệu giả để thực hiện hành vi trái pháp luật xâm phạm an ninh quốc gia hoặc trật tự quản lý hành chính đặc biệt.",
            "family_bg": "Từng làm thợ in ấn quảng cáo, đã ly hôn, đang nuôi con nhỏ và mẹ già; có 01 tiền án về tội Làm giả tài liệu năm 2020.",
            "crime_time": "Vận hành xưởng in, khắc dấu giả khép kín từ tháng 08/2025 đến tháng 03/2026, chủ yếu làm việc từ 22h00 đêm đến 03h00 sáng.",
            "tools_where": "Mua máy khắc Laser CNC, máy in thẻ nhựa nhiệt Hiti CS200e và mực phản quang UV từ đầu nậu thiết bị in tại TP.HCM tháng 07/2025 với giá 95 triệu đồng.",
            "accomplices": "Thuê 02 đối tượng chạy quảng cáo Facebook/Zalo ('Nhận làm giấy tờ nhanh bảo mật') hưởng 30% đơn hàng và giao hàng qua shipper ẩn danh.",
            "motive_excuse": "Khai chỉ làm giấy tờ giả vì mục đích kiếm tiền mưu sinh như các xưởng làm bằng giả thông thường, khách đặt qua mạng gửi ảnh thì làm chứ không biết khách là đối tượng tình báo hay truy nã.",
            "evidences": [
                ("EV01", "Ổ cứng máy tính điều khiển máy khắc Laser chứa 85 mẫu thiết kế vector con dấu mật của các cơ quan (SHA-256)"),
                ("EV02", "Biên bản khám xét khẩn cấp thu giữ máy in thẻ chip, máy khắc dấu và 120 phôi hộ chiếu, giấy tờ giả"),
                ("EV03", "Kết luận giám định kỹ thuật hình sự về chữ ký, hình dấu giả trên các tài liệu đã phát tán"),
                ("EV04", "Nhật ký đặt hàng làm giấy tờ giả từ các đối tượng trong chuyên án xâm phạm an ninh quốc gia")
            ]
        },
        "Điều 347 - Tội vi phạm quy định về xuất cảnh, nhập cảnh; tội ở lại Việt Nam trái phép": {
            "suspect": "LÝ A TÒNG (SN 1990 - Đối tượng đã bị xử phạt hành chính nhưng tiếp tục vượt biên trái phép)",
            "profile": "Đã bị xử phạt hành chính về hành vi qua lại biên giới quốc gia không làm thủ tục xuất nhập cảnh tháng 01/2026 nhưng tiếp tục lén lút vượt biên qua đường mòn để mang vác hàng thuê.",
            "must_prove": "Chứng minh yếu tố nhân thân 'đã bị xử phạt vi phạm hành chính về hành vi này mà còn vi phạm' và hành vi xuất nhập cảnh trái phép.",
            "family_bg": "Lao động tự do vùng biên, vợ làm ruộng, có 02 con nhỏ, kinh tế khó khăn.",
            "crime_time": "Lén lút vượt biên qua khu vực đường mòn mốc giới lúc 22h15 ngày 04/03/2026.",
            "tools_where": "Sử dụng đèn pin đội đầu và điện thoại gắn SIM nhà mạng bên kia biên giới mua tại chợ phiên.",
            "accomplices": "Đi cùng 01 người dẫn đường tên Páo để nhận vác hàng thuê cho chủ hàng bên kia biên giới với tiền công 1,5 triệu đồng/chuyến.",
            "motive_excuse": "Khai vì ở nhà không có việc làm, nghe người ta gọi sang bên kia biên giới bốc vác hàng trả tiền mặt ngay trong đêm nên liều đi kiếm tiền mua gạo cho con.",
            "evidences": [
                ("EV01", "Quyết định xử phạt vi phạm hành chính trước đó (chưa hết thời hiệu) lưu trong hồ sơ nghiệp vụ"),
                ("EV02", "Biên bản bắt người phạm tội quả tang tại khu vực mốc giới khi đang vượt biên trái phép"),
                ("EV03", "Dữ liệu định vị và lịch sử di chuyển trích xuất từ điện thoại thông minh của bị can (SHA-256)"),
                ("EV04", "Lời khai của người dẫn đường và biên bản nhận dạng hiện trường đường mòn biên giới")
            ]
        },
        "Điều 348 & 324 - Tổ chức xuất cảnh trái phép & Rửa tiền (Chuyên án đặc biệt do Bộ trưởng BCA giao)": {
            "suspect": "PHẠM QUỐC TOÀN (SN 1981 - Cầm đầu đường dây liên tỉnh tổ chức xuất cảnh trái phép & rửa tiền)",
            "profile": "Móc nối giữa các đầu mối tại Quảng Ninh, Hà Nội, TP.HCM và nước ngoài để đưa người xuất cảnh trái phép bằng hồ sơ ngụy tạo, đồng thời vận hành đường dây rửa tiền hơn 120 tỷ đồng qua USDT.",
            "must_prove": "Chứng minh tính chất có tổ chức, quy mô liên tỉnh/quốc tế theo Quyết định giao điều tra của Bộ trưởng BCA; làm rõ nguồn gốc dòng tiền bất hợp pháp.",
            "family_bg": "Giám đốc công ty thương mại dịch vụ, vợ đứng tên 03 bất động sản lớn, có 02 con đang học trường quốc tế.",
            "crime_time": "Điều hành đường dây từ tháng 02/2025 đến tháng 03/2026 với hơn 350 giao dịch chuyển tiền ngầm xuyên biên giới.",
            "tools_where": "Trang bị hệ thống 06 máy trạm giao dịch P2P, 40 điện thoại cài App ngân hàng doanh nghiệp ma tại văn phòng tầng 18 tòa nhà ở quận Nam Từ Liêm.",
            "accomplices": "Chỉ đạo trực tiếp 05 đàn em tại Hà Nội, Quảng Ninh, TP.HCM (trong đó có Lê Thị Hương làm kế toán trưởng đường dây và Trần Văn Đạt quản lý đội gom USDT).",
            "motive_excuse": "Khai công ty chỉ làm dịch vụ tư vấn visa thương mại hợp pháp và đổi tiền ngoại tệ giúp khách hàng hưởng chênh lệch tỷ giá 1-2% chứ không biết nguồn tiền 120 tỷ là tiền phạm tội.",
            "evidences": [
                ("EV01", "Biên bản thu giữ máy trạm điều hành giao dịch tiền ảo bằng C500-Forensic HID kèm mã băm SHA-256"),
                ("EV02", "Hệ thống sổ sách điện tử ghi nhận hơn 350 lượt chuyển tiền ngầm xuyên biên giới"),
                ("EV03", "Sơ đồ truy vết chuỗi ví Blockchain TRC-20/ERC-20 quy đổi 120 tỷ đồng qua các tài khoản ngân hàng trung gian"),
                ("EV04", "Văn bản phân công thụ lý chuyên án đặc biệt và tài liệu tương trợ tư pháp hình sự quốc tế")
            ]
        },
        "Điều 349 - Tội tổ chức, môi giới cho người khác trốn đi nước ngoài hoặc ở lại nước ngoài trái phép": {
            "suspect": "HOÀNG THỊ LAN (SN 1983 - Giám đốc công ty tư vấn du học/lao động trá hình)",
            "profile": "Sử dụng pháp nhân công ty du lịch để làm hồ sơ giả bảo lãnh cho 35 công dân xuất cảnh dưới danh nghĩa đi du lịch ngắn ngày rồi tổ chức cho họ trốn ở lại nước ngoài lao động trái phép, thu lợi 4,2 tỷ đồng.",
            "must_prove": "Chứng minh hành vi tổ chức, môi giới nhằm mục đích VỤ LỢI kinh tế (phân biệt với Điều 120); xác định số lượng người được đưa đi và số tiền thu lợi bất chính.",
            "family_bg": "Đã kết hôn, chồng làm kinh doanh vận tải, có 02 con; công ty du lịch gặp khó khăn tài chính sau dịch nên chuyển sang làm hồ sơ trốn ở lại.",
            "crime_time": "Tổ chức 06 đoàn khách xuất cảnh và trốn ở lại từ tháng 05/2025 đến tháng 02/2026.",
            "tools_where": "Mua các bộ phôi sổ tiết kiệm giả, hợp đồng lao động khống và con dấu công ty ma từ đối tượng Nguyễn Hữu Phước (vụ Điều 341) với giá 5 triệu đồng/bộ.",
            "accomplices": "Phối hợp với đầu mối đón người ở nước ngoài tên 'Kevin Nguyễn' và 03 nhân viên sale tuyển nguồn khách tại các tỉnh Nghệ An, Hà Tĩnh, Quảng Bình.",
            "motive_excuse": "Khai rằng công ty chỉ làm thủ tục tour du lịch hợp pháp, còn việc khách sang đến sân bay nước ngoài tự ý xé hộ chiếu bỏ trốn khỏi đoàn là ý muốn tự phát của khách.",
            "evidences": [
                ("EV01", "Cơ sở dữ liệu kế toán nội bộ trên máy tính bị can (SHA-256) ghi rõ mức thu từ 120 - 150 triệu đồng/người trốn ở lại"),
                ("EV02", "35 bộ hồ sơ xin thị thực có sử dụng hợp đồng lao động, giấy xác nhận số dư ngân hàng giả mạo"),
                ("EV03", "Tin nhắn WhatsApp/Zalo hướng dẫn khách hàng cách hủy sim, trốn khỏi đoàn ngay khi xuống sân bay nước ngoài"),
                ("EV04", "Văn bản thông báo của Cơ quan đại diện ngoại giao và Cục Quản lý xuất nhập cảnh về 35 trường hợp trốn ở lại")
            ]
        },
        "Điều 350 - Tội cưỡng ép người khác trốn đi nước ngoài hoặc ở lại nước ngoài trái phép": {
            "suspect": "TRẦN VĂN HÙNG (SN 1987 - Đối tượng thu giữ hộ chiếu, đe dọa vũ lực ép nạn nhân ở lại)",
            "profile": "Sau khi dụ dỗ đưa 08 lao động sang bên kia biên giới với chiêu bài 'việc nhẹ lương cao', bị can thu giữ toàn bộ giấy tờ tùy thân, đánh đập và ép ký giấy nợ khống buộc ở lại làm việc trái phép.",
            "must_prove": "Chứng minh hành vi dùng vũ lực, đe dọa dùng vũ lực hoặc thủ đoạn khác (thu giữ giấy tờ, khống chế nợ khống) buộc người khác ở lại nước ngoài trái ý muốn.",
            "family_bg": "Độc thân, có 01 tiền án về tội Cố ý gây thương tích; từng sang làm quản lý khu tự trị ở nước ngoài từ năm 2024.",
            "crime_time": "Thực hiện hành vi thu giữ hộ chiếu và giam lỏng, cưỡng ép các nạn nhân từ tháng 10/2025 đến khi bị bắt tháng 02/2026.",
            "tools_where": "Sử dụng dùi cui điện, còng số 8 tự chế và két sắt bảo mật dùng để khóa giữ hộ chiếu, CCCD của nạn nhân.",
            "accomplices": "Làm tổng quản lý dưới trướng ông chủ người nước ngoài tên 'A Thành'; trực tiếp chỉ đạo 03 bảo vệ người Việt canh giữ các nạn nhân.",
            "motive_excuse": "Khai rằng bản thân cũng chỉ là người làm thuê ăn lương 25 triệu/tháng của ông chủ nước ngoài, việc giữ hộ chiếu là để trừ tiền chi phí vé xe ứng trước cho lao động.",
            "evidences": [
                ("EV01", "Video và đoạn ghi âm bị can đe dọa, đánh đập ép các nạn nhân ký giấy nhận nợ khống thu giữ trên điện thoại (SHA-256)"),
                ("EV02", "Biên bản thu giữ 08 cuốn hộ chiếu và thẻ CCCD của các nạn nhân bị cất giấu trong két sắt của bị can"),
                ("EV03", "Đơn tố giác và lời khai thống nhất của các nạn nhân sau khi được lực lượng chức năng giải cứu về nước"),
                ("EV04", "Kết luận giám định thương tích của các nạn nhân và sao kê tiền chuộc gia đình nạn nhân đã chuyển")
            ]
        }
    },

    "NHÓM 4: Tội phạm do cán bộ cơ quan tư pháp thực hiện hoặc Chuyên án tham nhũng, chức vụ đặc thù giao ANĐT thụ lý": {
        "Điều 354 & 356 - Tội nhận hối lộ & Lợi dụng chức vụ, quyền hạn trong khi thi hành công vụ": {
            "suspect": "TRẦN MINH QUANG (SN 1974 - Cán bộ có thẩm quyền trong lĩnh vực cấp phép/quản lý đặc thù)",
            "profile": "Người có chức vụ, quyền hạn và hiểu biết rất sâu về pháp luật; vì lòng tham tiền bạc đã câu kết với doanh nghiệp sân sau nhận hối lộ qua ví lạnh Ledger Nano (200.000 USDT) và hợp đồng chuyển nhượng đất khống.",
            "must_prove": "Chứng minh hành vi lợi dụng chức vụ, quyền hạn làm trái công vụ; làm rõ sự thỏa thuận nhận tiền/lợi ích vật chất và mối quan hệ nhân quả với quyết định hành chính trái pháp luật.",
            "evidences": [
                ("EV01", "Tập tin Excel 'Sổ kế toán kép' đã xóa được khôi phục từ máy chủ doanh nghiệp đưa hối lộ (SHA-256) ghi rõ các khoản chi cho 'Anh Q.'"),
                ("EV02", "Dữ liệu trích xuất lịch sử định vị và camera an ninh xác nhận cuộc gặp giao nhận vali tiền mặt / ví lạnh Ledger Nano tại hầm đỗ xe"),
                ("EV03", "Sơ đồ truy vết dòng tiền hối lộ được rửa qua hợp đồng mua bán bất động sản khống đứng tên em rể của bị can"),
                ("EV04", "Kết luận giám định tư pháp về thiệt hại ngân sách nhà nước và các bút phê chỉ đạo trái quy định trên hồ sơ cấp phép")
            ]
        },
        "Điều 361 - Tội cố ý làm lộ bí mật công tác; tội chiếm đoạt, mua bán hoặc tiêu hủy tài liệu bí mật công tác": {
            "suspect": "ĐỖ MINH TUẤN (SN 1982 - Cán bộ tiết lộ kế hoạch thanh tra, kiểm tra chuyên ngành)",
            "profile": "Vì cần tiền trả nợ cá nhân (nhận 200 triệu đồng) và nể nang chỗ quen biết, bị can đã cố ý thông báo trước lịch trình kiểm tra đột xuất (thuộc diện Bí mật công tác) cho đối tượng vi phạm tẩu tán tang vật.",
            "must_prove": "Chứng minh thông tin bị tiết lộ thuộc phạm vi 'Bí mật công tác' của cơ quan, tổ chức; làm rõ lỗi cố ý trực tiếp và động cơ vụ lợi tiền bạc hoặc động cơ cá nhân khác.",
            "evidences": [
                ("EV01", "Dữ liệu khôi phục tin nhắn tự hủy trên ứng dụng Telegram giữa bị can Tuấn và đối tượng bị kiểm tra (SHA-256)"),
                ("EV02", "Văn bản quy định danh mục Bí mật công tác của cơ quan chủ quản và biên bản xác nhận việc tẩu tán tang vật"),
                ("EV03", "Lịch sử cuộc gọi và dữ liệu định vị trạm thu phát sóng (BTS) xác nhận cuộc gặp mật trước giờ kiểm tra 06 tiếng"),
                ("EV04", "Sao kê giao dịch chuyển khoản 200 triệu đồng vào tài khoản chứng khoán của bị can")
            ]
        },
        "Điều 365 & 389 - Tội môi giới hối lộ & Tội che giấu tội phạm (Trong chuyên án xâm phạm ANQG)": {
            "suspect": "LÊ QUANG ĐẠO (SN 1976 - Đối tượng trung gian nhận 3,5 tỷ đồng để móc nối tiêu hủy chứng cứ)",
            "profile": "Vì hám lợi khoản tiền hoa hồng môi giới lớn, dù biết rõ đối tượng cầm đầu đường dây đang bị truy xét, bị can vẫn nhận 3,5 tỷ đồng để thuê người xóa dữ liệu máy chủ và bố trí nơi ẩn náu.",
            "must_prove": "Chứng minh hành vi làm trung gian giữa người đưa và người nhận hối lộ (Điều 365) đồng thời cố ý che giấu người phạm tội, xóa dấu vết, tang vật cản trở việc điều tra (Điều 389).",
            "evidences": [
                ("EV01", "Bản ghi âm cuộc trao đổi thỏa thuận 'giá chạy án' và phương án xóa dữ liệu máy chủ thu giữ trên thiết bị của bị can (SHA-256)"),
                ("EV02", "Biên bản khám xét nơi ẩn náu do bị can Đạo thuê đứng tên để che giấu đối tượng đang bị truy nã"),
                ("EV03", "Sơ đồ truy vết 3,5 tỷ đồng nhận từ gia đình đối tượng phạm tội qua 03 tài khoản ngân hàng trung gian"),
                ("EV04", "Lời khai của kỹ thuật viên được bị can Đạo thuê để xóa dữ liệu camera và ổ cứng máy chủ")
            ]
        },
        "Điều 370, 371 & 375 - Tội ra quyết định trái pháp luật & Tội làm sai lệch hồ sơ vụ án": {
            "suspect": "NGÔ QUỐC KHÁNH (SN 1979 - Cán bộ có thẩm quyền tiến hành hoạt động tố tụng)",
            "profile": "Trong quá trình giải quyết vụ án liên quan đến đường dây buôn lậu - rửa tiền xuyên biên giới, bị can đã bị mua chuộc bằng tiền và lợi ích vật chất nên tự ý rút bớt 03 biên bản lời khai quan trọng, sửa chữa tài liệu để ra quyết định đình chỉ trái pháp luật.",
            "must_prove": "Chứng minh chủ thể là người có thẩm quyền tiến hành tố tụng; hành vi thêm, bớt, sửa đổi, đánh tráo tài liệu làm sai lệch nội dung vụ án và cố ý ra quyết định biết rõ là trái pháp luật.",
            "evidences": [
                ("EV01", "Bản sao lưu nhật ký hệ thống số hóa hồ sơ (Audit Log SHA-256) chứng minh 03 biên bản gốc đã bị bị can rút bỏ khỏi hồ sơ"),
                ("EV02", "Kết luận giám định kỹ thuật hình sự phát hiện dấu vết tẩy xóa, thay trang và ngụy tạo chữ ký trên các bút lục"),
                ("EV03", "Dữ liệu trích xuất tin nhắn thỏa thuận ngầm giữa bị can với người nhà của đối tượng cầm đầu đường dây"),
                ("EV04", "Quyết định hủy bỏ quyết định trái pháp luật của Viện kiểm sát cấp trên và biên bản kiểm tra hồ sơ vụ án")
            ]
        }
    }
}

import json
import csv
import os

CUSTOM_DATA_FILE = "c500_custom_cases_qa.json"

# ==============================================================================
# ĐỘNG CƠ PHẠM TỘI ĐA DẠNG (TIỀN BẠC, BỊ DỤ DỖ, BỊ ÉP BUỘC, NHẬN THỨC, CHÍNH TRỊ...)
# ==============================================================================
MOTIVE_PROFILES = [
    (
        "Động cơ 1: Vì TIỀN BẠC / Túng quẫn nợ nần / Hám lợi vật chất (Làm thuê lấy tiền)",
        "Bị can không có lý tưởng chính trị chống đối sâu sắc mà chủ yếu vì món lợi kinh tế trước mắt, nợ nần hoặc muốn kiếm tiền nhanh (nhận USD/USDT/tiền mặt) nên bất chấp pháp luật.",
        "Điểm yếu tâm lý: Sợ vừa mất hết tài sản thu lợi bất chính vừa phải ngồi tù dài hạn; dễ khai báo nếu ĐTV chứng minh được dòng tiền và giải thích việc tự nguyện nộp lại tiền thu lợi bất chính sẽ được giảm nhẹ (Điều 51 BLHS)."
    ),
    (
        "Động cơ 2: BỊ DỤ DỖ, LỪA GẠT, THAO TÚNG TÂM LÝ ('Việc nhẹ lương cao' / Nghe lời đường mật)",
        "Ban đầu bị các đối tượng xấu trên mạng xã hội hoặc người quen dẫn dắt, hứa hẹn công việc hợp pháp, viện trợ học bổng, đầu tư... sau đó bị cuốn sâu vào chuỗi hành vi phạm tội.",
        "Điểm yếu tâm lý: Luôn cảm thấy mình cũng là 'nạn nhân' bị lợi dụng; rất dễ mủi lòng và hợp tác tố giác kẻ cầm đầu khi ĐTV phân hóa rõ người chủ mưu với người bị lôi kéo."
    ),
    (
        "Động cơ 3: BỊ CƯỠNG ÉP, ĐE DỌA, KHỐNG CHẾ (Bị giữ giấy tờ / Nắm thóp sai phạm cũ / Đe dọa gia đình)",
        "Bị tổ chức tội phạm nắm giữ điểm yếu cá nhân, clip nhạy cảm, khoản nợ khống hoặc đe dọa sự an toàn của vợ con, gia đình nên buộc phải làm theo sự sai khiến.",
        "Điểm yếu tâm lý: Hoảng sợ cao độ; cần ĐTV cam kết cơ chế bảo vệ người khai báo và gia đình để bị can yên tâm trút bỏ gánh nặng."
    ),
    (
        "Động cơ 4: THIẾU HIỂU BIẾT PHÁP LUẬT / A dua theo hội nhóm / Nhận thức hạn chế",
        "Trình độ nhận thức pháp luật hạn chế, nghe theo lời xúi giục của đám đông, hội nhóm kín hoặc hủ tục mà không lường hết hậu quả nghiêm trọng đối với an ninh quốc gia.",
        "Điểm yếu tâm lý: Khi được ĐTV phân tích thấu tình đạt lý và cho xem hậu quả thực tế, bị can rất nhanh ăn năn hối cải."
    ),
    (
        "Động cơ 5: BẤT MẴN CÁ NHÂN / Thù tức cục bộ bị kẻ xấu lợi dụng kích động",
        "Xuất phát từ mâu thuẫn trong công việc, đất đai hoặc cuộc sống cá nhân, bị các phần tử xấu bơm thổi, tài trợ tiền để biến bức xúc cá nhân thành hành vi vi phạm pháp luật.",
        "Điểm yếu tâm lý: Tự ái cao; ĐTV cần lắng nghe đúng mực, tách bạch bức xúc cá nhân với hành vi vi phạm và vạch trần việc kẻ xấu chỉ coi bị can là 'con tốt thí'."
    ),
    (
        "Động cơ 6: VỤ LỢI CHỨC VỤ / Bảo vệ lợi ích nhóm & Che giấu tài sản sân sau",
        "Lợi dụng vị trí công tác, thẩm quyền được giao để nhận hối lộ, trục lợi hoặc làm sai lệch hồ sơ vì tiền và quan hệ lợi ích.",
        "Điểm yếu tâm lý: Sợ mất danh dự gia đình và bị kê biên toàn bộ tài sản; cần dùng chứng cứ truy vết tài sản và nhật ký điện tử để khóa chặt."
    ),
    (
        "Động cơ 7: TƯ TƯỞNG CỰC ĐOAN / Câu kết tổ chức phản động nhằm chống chính quyền nhân dân",
        "Có ý thức chống đối rõ rệt, chủ động móc nối với các tổ chức phản động lưu vong hoặc thế lực thù địch để thực hiện hành vi xâm phạm ANQG.",
        "Điểm yếu tâm lý: Ngoan cố cao nhưng sẽ sụp đổ khi thấy bằng chứng kẻ cầm đầu ở nước ngoài sống xa hoa trên tiền quyên góp và sẵn sàng bỏ rơi cấp dưới."
    )
]


# ==============================================================================
# TỰ ĐỘNG MỞ RỘNG KHO VẬT CHỨNG LÊN 10 MỤC (EV01 -> EV10) & CÂU HỎI MẪU CHO MỌI TỘI DANH
# ==============================================================================
def _upgrade_all_crimes_to_10_evidences():
    """Đảm bảo tất cả các tội danh trong 4 nhóm đều có đủ từ 10 vật chứng/chứng cứ đặc thù (EV01 - EV10) và ngân hàng câu hỏi riêng."""
    for group_name, crimes_dict in SECURITY_CRIMES_DB.items():
        for crime_title, cdata in crimes_dict.items():
            existing_evs = list(cdata.get("evidences", []))
            suspect_short = cdata["suspect"].split("(")[0].strip()

            extra_templates = [
                ("EV05", f"Biên bản trích xuất lịch sử định vị trạm thu phát sóng di động (Cell-site BTS) xác nhận mặt bằng di chuyển của {suspect_short} khớp 100% với thời gian gây án"),
                ("EV06", f"Dữ liệu khôi phục vùng nhớ chưa cấp phát (Unallocated Space) trên thiết bị của {suspect_short} chứa các tệp tin nháp đã bị xóa (Mã băm SHA-256)"),
                ("EV07", f"Sao kê chi tiết 18 giao dịch tài khoản ngân hàng / ví điện tử chứng minh việc chi tiêu cá nhân từ nguồn tiền phạm tội trong vụ '{crime_title.split(' - ')[0]}'"),
                ("EV08", f"Biên bản nhận dạng và lời khai đối chất của nhân chứng / người liên quan trực tiếp xác nhận vai trò thực hành của {suspect_short}"),
                ("EV09", f"Kết luận giám định kỹ thuật hình sự (dấu vết đường vân, giọng nói sinh trắc học hoặc chữ ký số) của Viện Khoa học hình sự Bộ Công an đối với {suspect_short}"),
                ("EV10", f"Băng ghi âm, ghi hình trinh sát kỹ thuật và nhật ký kết nối địa chỉ IP gốc (ISP Connection Log) không thể chối cãi của {suspect_short}")
            ]
            existing_codes = {code for code, _ in existing_evs}
            for code, desc in extra_templates:
                if code not in existing_codes and len(existing_evs) < 10:
                    existing_evs.append((code, desc))
            cdata["evidences"] = existing_evs

            if "custom_qa" not in cdata:
                cdata["custom_qa"] = [
                    {
                        "question": f"Bị can {suspect_short} hãy khai rõ: Bị can thực hiện việc này là vì cần tiền tiêu xài, bị ai đó dụ dỗ lôi kéo hay vì mục đích nào khác?",
                        "keywords": ["vì tiền", "dụ dỗ", "lôi kéo", "mục đích nào khác", "tại sao làm"],
                        "ans_high_res": f"Tôi đã nói rồi, lúc đó tôi chỉ nghĩ đơn giản là kiếm thêm chút tiền trang trải cuộc sống và nghe người ta nói không sao thì làm, chứ tôi không lường trước việc bị khép vào '{crime_title}' nặng như vậy!",
                        "ans_mid_res": f"Thực sự tôi vừa hám tiền vừa bị họ dụ dỗ từng bước một... Ban đầu họ chuyển cho tôi một khoản nhỏ làm tin, sau đó họ nắm thóp việc tôi đã nhận tiền nên ép tôi phải làm tiếp.",
                        "ans_low_res": f"Tôi xin khai thật toàn bộ: Xuất phát từ lòng tham tiền bạc và sự nhẹ dạ khi bị lôi kéo, tôi đã nhận tiền và thực hiện hành vi [{cdata['profile']}]. Tôi vô cùng hối hận!"
                    },
                    {
                        "question": f"Số tiền và lợi ích vật chất mà bị can đã nhận trong vụ '{crime_title.split(' - ')[0]}' tổng cộng là bao nhiêu, nhận qua đâu và hiện cất giấu ở đâu?",
                        "keywords": ["bao nhiêu tiền", "nhận qua đâu", "cất giấu ở đâu", "số tiền", "tài sản"],
                        "ans_high_res": "Những khoản tiền trong tài khoản và ví điện tử của tôi là tiền làm ăn cá nhân và vay mượn bạn bè, không liên quan đến hành vi phạm tội nào cả!",
                        "ans_mid_res": "Tôi có nhận một số khoản chuyển qua USDT và tài khoản trung gian... Nhưng tôi đã dùng trả nợ một phần rồi, nếu tôi tự nguyện nộp lại phần còn lại thì có được giảm án không cán bộ?",
                        "ans_low_res": "Tôi xin khai nhận toàn bộ số tiền thu lợi bất chính như trong sao kê EV03 và EV07. Tôi xin cung cấp mật khẩu ví và tác động gia đình nộp lại 100% để khắc phục hậu quả!"
                    },
                    {
                        "question": f"Ai là người đầu tiên móc nối, hướng dẫn kỹ thuật và cung cấp công cụ cho bị can {suspect_short} thực hiện hành vi này?",
                        "keywords": ["ai là người đầu tiên", "móc nối", "hướng dẫn kỹ thuật", "cung cấp công cụ", "ai chỉ đạo"],
                        "ans_high_res": "Tôi chỉ trao đổi với một tài khoản ẩn danh trên mạng xã hội, không biết tên thật hay địa chỉ của họ ở đâu.",
                        "ans_mid_res": "Người đó dùng tài khoản Telegram ẩn danh nhưng trong một lần gọi video tôi có chụp lại màn hình và biết địa chỉ ví nhận tiền của ông ta...",
                        "ans_low_res": "Tôi xin khai rõ toàn bộ thông tin về đối tượng cầm đầu đã móc nối, cung cấp công cụ và chỉ đạo tôi như trong chứng cứ EV02 và EV08 đã phản ánh!"
                    }
                ]

    if os.path.exists(CUSTOM_DATA_FILE):
        try:
            with open(CUSTOM_DATA_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
            for g_k, g_val in saved.items():
                if g_k not in SECURITY_CRIMES_DB:
                    SECURITY_CRIMES_DB[g_k] = {}
                for c_k, c_val in g_val.items():
                    c_val["evidences"] = [tuple(x) for x in c_val.get("evidences", [])]
                    SECURITY_CRIMES_DB[g_k][c_k] = c_val
        except Exception:
            pass


_upgrade_all_crimes_to_10_evidences()


# ==============================================================================
# MA TRẬN 24 MỨC ĐỘ NHÂN CÁCH CHUYÊN SÂU & CHIẾN THUẬT KHẮC CHẾ ĐTV
# ==============================================================================
PERSONA_MATRIX_24 = [
    ("Mức 1: Cực đoan chính trị, mù quáng tư tưởng, giữ thái độ 'Bất hợp tác tuyệt đối'", 96, 15, "Chiến thuật ĐTV: Tuân thủ nghiêm Điều 60 BLTTHS; dùng chứng cứ vạch trần bản chất vụ lợi của kẻ cầm đầu ở nước ngoài để phá vỡ ảo tưởng chính trị."),
    ("Mức 2: Đã qua huấn luyện phản tình báo & chống thẩm vấn chuyên nghiệp của nước ngoài", 95, 10, "Chiến thuật ĐTV: Đặt câu hỏi vây ép kết hợp công bố ngắt quãng dữ liệu trinh sát kỹ thuật và mã băm SHA-256 làm sụp đổ vỏ bọc hợp pháp."),
    ("Mức 3: Quanh co chối tội, khai báo nhỏ giọt mang tính 'Thăm dò' tài liệu của ĐTV", 88, 25, "Chiến thuật ĐTV: Hỏi mở để bị can bộc lộ lời khai gian dối vào biên bản, sau đó tung chứng cứ quyết định để bóc trần mâu thuẫn."),
    ("Mức 4: Lợi dụng hiểu biết công nghệ cao (VPN, Tor, Crypto, AI) để phủ nhận chứng cứ số", 92, 20, "Chiến thuật ĐTV: Công bố Biên bản thu giữ RAM trực tiếp (Live Forensics), Session Token và sơ đồ truy vết On-chain theo chuẩn Điều 107 BLTTHS."),
    ("Mức 5: Thừa nhận hành vi nhưng khai làm 'Vì tiền bạc / Bị dụ dỗ', chối bỏ mục đích chính trị", 84, 32, "Chiến thuật ĐTV: Ghi nhận động cơ vụ lợi kinh tế, đồng thời chứng minh bị can nhận thức rõ hậu quả nguy hại cho ANQG nhưng vẫn cố ý thực hiện vì tiền."),
    ("Mức 6: Lợi dụng am hiểu pháp luật, cựu cán bộ/chức vụ để bắt bẻ từng câu chữ tố tụng", 90, 20, "Chiến thuật ĐTV: Tuyệt đối không mớm cung; chuẩn hóa 100% thủ tục Điều 60, Điều 183 BLTTHS; khóa chặt bằng hệ thống chứng cứ vật chất và giám định tư pháp."),
    ("Mức 7: Thủ đoạn 'Phản cung đồng loạt', vu khống bức cung hoặc giả bệnh hiểm nghèo/tâm thần", 89, 35, "Chiến thuật ĐTV: Trích xuất trực tiếp file Ghi âm, ghi hình có âm thanh (TTLT 01/2018) và thông báo kết quả giám định y khoa để vô hiệu hóa kịch bản giả bệnh."),
    ("Mức 8: Đổ vấy toàn bộ trách nhiệm chủ mưu cho 'đối tượng ở nước ngoài' hoặc người đã trốn", 82, 30, "Chiến thuật ĐTV: Công bố dữ liệu phân công nhiệm vụ, tỷ lệ ăn chia kinh phí và vai trò thực hành tích cực của bị can tại nội địa."),
    ("Mức 9: Tâm lý dao động, sợ bị tổ chức phản động/đồng bọn trả thù gia đình nếu khai báo", 70, 65, "Chiến thuật ĐTV: Giải thích cơ chế bảo vệ người hợp tác, gia đình bị can và chính sách khoan hồng đặc biệt tại khoản 3 Điều 108-122 & Điều 51 BLHS."),
    ("Mức 10: Chế độ Đối chất Đa tác nhân (Đấu tranh mâu thuẫn lời khai giữa các đồng phạm - Đ.189)", 86, 45, "Chiến thuật ĐTV: Sử dụng lời khai đã thành khẩn của đồng phạm cấp dưới kết hợp dữ liệu giao dịch để phá vỡ liên minh công - thủ."),
    ("Mức 11: Lợi dụng đức tin tôn giáo cực đoan / hủ tục để khước từ trả lời cơ quan pháp luật", 84, 40, "Chiến thuật ĐTV: Phân tích rõ ranh giới giữa tự do tín ngưỡng hợp pháp với hành vi lợi dụng tôn giáo xâm phạm ANQG; kết hợp lời khai chức sắc uy tín."),
    ("Mức 12: Tâm lý 'Hy sinh đời bố', chấp nhận chịu án một mình để che giấu tài sản/sân sau", 91, 25, "Chiến thuật ĐTV: Công bố sơ đồ truy vết dòng tiền rửa qua tài sản đứng tên người thân/ví lạnh để chứng minh tài sản phạm tội chắc chắn bị thu hồi."),
    ("Mức 13: Trí thức biến chất, ngụy biện dưới chiêu bài 'Phản biện xã hội ôn hòa'", 88, 20, "Chiến thuật ĐTV: Phân tích ranh giới pháp lý giữa quyền góp ý hợp pháp với hành vi bịa đặt, phỉ báng chính quyền (Đ.117) có nhận tài trợ nước ngoài."),
    ("Mức 14: Điệp viên vỏ bọc chuyên gia/doanh nhân, áp dụng quy tắc 'Ngăn cách đơn tuyến'", 94, 15, "Chiến thuật ĐTV: Công bố tài liệu trinh sát kỹ thuật về hộp thư chết (Dead-drop), lịch sử giải mã PGP và dòng tiền ẩn danh Monero."),
    ("Mức 15: Tội phạm công nghệ cao dùng Anti-Forensics (TailsOS, RAM-Disk) tự tin đã xóa sạch", 93, 18, "Chiến thuật ĐTV: Đưa ra Biên bản trích xuất nóng bộ nhớ khả biến (Live RAM Capture) bằng C500-Forensic HID khi máy đang mở khóa."),
    ("Mức 16: Cầm đầu đường dây tiền giả/vũ khí dùng tiếng lóng & giao dịch 'Tay ba giấu mặt'", 87, 28, "Chiến thuật ĐTV: Kết hợp kết luận giám định kỹ thuật hình sự (vân tay, ADN trên tang vật) với sơ đồ đối soát ví USDT và bưu kiện ẩn danh."),
    ("Mức 17: Khai nhận 'Vô ý làm lộ' (Điều 338) để né tránh tội 'Gián điệp / Cố ý làm lộ BMNN' (Điều 110/337)", 85, 35, "Chiến thuật ĐTV: Chứng minh hành vi tắt phần mềm bảo mật, chủ động chụp ảnh tài liệu mật và nhận khoản tiền thù lao tương ứng."),
    ("Mức 18: Lợi dụng yếu tố nước ngoài / quy chế pháp nhân quốc tế để trì hoãn khai báo", 89, 22, "Chiến thuật ĐTV: Khẳng định nguyên tắc chủ quyền tài phán hình sự tại Điều 5 BLHS và công bố tài liệu tương trợ tư pháp hình sự."),
    ("Mức 19: Khủng hoảng tâm lý khi phát hiện đầu mối ở nước ngoài đã 'Bỏ rơi, quỵt tiền, cắt liên lạc'", 60, 78, "Chiến thuật ĐTV: Đánh mạnh vào cảm giác bị lừa gạt, lợi dụng; cho xem bằng chứng kẻ cầm đầu ở nước ngoài trục lợi quỹ tài trợ để cảm hóa."),
    ("Mức 20: Cựu cán bộ tư pháp/chức vụ dùng thủ đoạn 'Hợp thức hóa hồ sơ lùi ngày' để chối lỗi cố ý", 91, 25, "Chiến thuật ĐTV: Công bố nhật ký hệ thống số hóa (Audit Log SHA-256) và giám định tuổi mực/thời điểm tạo tệp tin điện tử."),
    ("Mức 21: Đối tượng bị dụ dỗ qua mạng ('việc nhẹ lương cao'), khóc lóc đổ lỗi do hoàn cảnh nghèo khó", 66, 72, "Chiến thuật ĐTV: Động viên tâm lý để bị can bình tĩnh, hướng dẫn bị can khai chi tiết từng bước bị dụ dỗ và nhận diện kẻ lôi kéo để lập công."),
    ("Mức 22: Người bị lôi kéo ở địa bàn nhạy cảm, nhận thức hạn chế, vừa sợ pháp luật vừa sợ tà đạo", 68, 70, "Chiến thuật ĐTV: Kiên trì giải thích chính sách dân tộc - tôn giáo của Đảng, Nhà nước và tách bạch người bị lôi kéo với kẻ chủ mưu."),
    ("Mức 23: Chiến thuật 'Khai báo thật - giả đan xen (7 phần thật, 3 phần giả)' nhằm đánh lạc hướng", 86, 30, "Chiến thuật ĐTV: Ghi nhận chi tiết lời khai vào biên bản, sau đó dùng dữ liệu định vị BTS và sao kê thời gian thực để bóc tách 3 phần giả."),
    ("Mức 24: Trạng thái sụp đổ hoàn toàn khi đồng phạm thân tín đối chất trực tiếp và giao nộp khóa mật mã", 40, 88, "Chiến thuật ĐTV: Chuyển sang Đối chất trực tiếp (Điều 189 BLTTHS) để khóa chặt biên bản nhận tội toàn diện.")
]

LEGAL_COMPARISON_DB = {
    "Điều 108": "Phân biệt Điều 108 (Phản bội Tổ quốc - Chủ thể bắt buộc là Công dân Việt Nam câu kết với nước ngoài) với Điều 110 (Tội gián điệp - Chủ thể có thể là người nước ngoài hoặc công dân VN hoạt động tình báo).",
    "Điều 109": "Phân biệt Khoản 1 Điều 109 (Người tổ chức, xúi giục, hoạt động đắc lực - khung 12 năm đến chung thân/tử hình) với Khoản 2 (Người đồng phạm khác bị dụ dỗ, lôi kéo - khung 05 năm đến 12 năm).",
    "Điều 112": "Phân biệt Điều 112 (Tội bạo loạn - Hoạt động vũ trang hoặc bạo lực có tổ chức NHẰM chống chính quyền nhân dân) với Điều 318 (Tội gây rối trật tự công cộng thuộc thẩm quyền Cảnh sát).",
    "Điều 113": "Phân biệt Điều 113 (Khủng bố NHẰM chống chính quyền nhân dân - Chương XIII) với Điều 299 (Tội khủng bố nhằm gây hoảng loạn công chúng hoặc ép buộc tổ chức quốc tế - Chương XXI).",
    "Điều 117": "Phân biệt Điều 117 (Làm, tàng trữ, phát tán thông tin NHẰM chống Nhà nước CHXHCN Việt Nam) với Điều 331 (Lợi dụng các quyền tự do dân chủ xâm phạm lợi ích của Nhà nước, quyền, lợi ích hợp pháp của tổ chức, cá nhân).",
    "Điều 120": "Phân biệt Điều 120 (Tổ chức, xúi giục người khác trốn đi nước ngoài NHẰM chống chính quyền nhân dân) với Điều 348/349 (Tổ chức xuất nhập cảnh trái phép / trốn đi nước ngoài vì mục đích VỤ LỢI TIỀN BẠC).",
    "Điều 337": "Phân biệt Điều 337 (Cố ý làm lộ Bí mật nhà nước - Thường vì động cơ tiền bạc/vụ lợi) với Điều 338 (Vô ý làm lộ Bí mật nhà nước - Do cẩu thả/tự tin) và Điều 361 (Cố ý làm lộ Bí mật công tác)."
}


# ==============================================================================
# HỘP THOẠI ĐĂNG NHẬP THÔNG TIN HỌC VIÊN KHI BẮT ĐẦU CHẠY CHƯƠNG TRÌNH
# ==============================================================================
class StudentLoginDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("ĐĂNG KÝ THÔNG TIN HỌC VIÊN THỰC HÀNH - HỌC VIỆN AN NINH NHÂN DÂN (C500)")
        self.geometry("620x420")
        self.configure(bg="#091E3A")
        self.resizable(False, False)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self._on_confirm)

        self.result_info = {
            "full_name": "Học viên Thực hành C500",
            "dob": "01/01/2004",
            "class_name": "B1-D55-ANĐT",
            "student_id": "SBD-001",
            "login_time": datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        }

        header = tk.Frame(self, bg="#091E3A", pady=12)
        header.pack(fill=tk.X)
        tk.Label(header, text="HỌC VIỆN AN NINH NHÂN DÂN - KHOA AN NINH ĐIỀU TRA", font=("Times New Roman", 12, "bold"), fg="#D4AF37", bg="#091E3A").pack()
        tk.Label(header, text="PHIẾU KHAI BÁO THÔNG TIN HỌC VIÊN TRƯỚC CA THỰC HÀNH", font=("Segoe UI", 13, "bold"), fg="#FFFFFF", bg="#091E3A").pack(pady=4)
        tk.Label(header, text="(Thông tin này được gắn trực tiếp vào Biên bản chấm điểm & Xuất file Word/Excel cuối ca)", font=("Segoe UI", 9, "italic"), fg="#93C5FD", bg="#091E3A").pack()

        form = tk.LabelFrame(self, text=" NHẬP THÔNG TIN CÁ NHÂN CỦA HỌC VIÊN ", font=("Segoe UI", 10, "bold"), bg="#FFFFFF", fg="#091E3A", padx=20, pady=15)
        form.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

        labels = [
            ("1. Họ và tên học viên (*):", "Nguyễn Văn An"),
            ("2. Ngày tháng năm sinh (*):", "15/08/2004"),
            ("3. Lớp / Chuyên ngành (*):", "B2-D55 - Điều tra hình sự (An ninh điều tra)"),
            ("4. Số báo danh / Mã học viên (*):", "SBD-2026-089")
        ]
        self.entries = []
        for row_idx, (lbl_text, default_val) in enumerate(labels):
            tk.Label(form, text=lbl_text, font=("Segoe UI", 10, "bold"), bg="#FFFFFF", fg="#1E293B").grid(row=row_idx, column=0, sticky=tk.W, pady=8, padx=(0, 12))
            ent = tk.Entry(form, font=("Segoe UI", 10), width=36, bg="#F8FAFC")
            ent.insert(0, default_val)
            ent.grid(row=row_idx, column=1, sticky=tk.EW, pady=8)
            self.entries.append(ent)

        form.columnconfigure(1, weight=1)

        btn_frame = tk.Frame(self, bg="#091E3A", pady=10)
        btn_frame.pack(fill=tk.X)
        tk.Button(
            btn_frame,
            text="✅ XÁC NHẬN THÔNG TIN & BẮT ĐẦU CA THỰC HÀNH ĐIỀU TRA",
            font=("Segoe UI", 10, "bold"),
            bg="#D4AF37",
            fg="#091E3A",
            padx=18,
            pady=6,
            cursor="hand2",
            command=self._on_confirm
        ).pack()

    def _on_confirm(self):
        name = self.entries[0].get().strip() or "Học viên Thực hành C500"
        dob = self.entries[1].get().strip() or "01/01/2004"
        cls_name = self.entries[2].get().strip() or "Khoa An ninh điều tra"
        sbd = self.entries[3].get().strip() or "SBD-001"

        self.result_info = {
            "full_name": name,
            "dob": dob,
            "class_name": cls_name,
            "student_id": sbd,
            "login_time": datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        }
        self.destroy()


# ==============================================================================
# LỚP ỨNG DỤNG CHÍNH: C500 INVESTIGATION SIMULATOR v6.0
# ==============================================================================
class C500InvestigationSimulatorV5(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PHẦN MỀM GIẢ LẬP ĐIỀU TRA AN NINH & ĐẤU TRÍ HỎI CUNG AI - C500-SecInvest Simulator v6.0")
        self.geometry("1440x920")
        self.configure(bg="#091E3A")

        # Thông tin học viên & Nhật ký trình tự thực hành
        self.student_info = {
            "full_name": "Chưa khai báo",
            "dob": "",
            "class_name": "",
            "student_id": "",
            "login_time": datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        }
        self.student_action_log = []

        # Trạng thái chuyên án hiện hành
        self.current_group = list(SECURITY_CRIMES_DB.keys())[0]
        self.current_crime = list(SECURITY_CRIMES_DB[self.current_group].keys())[0]
        self.resistance_score = 85
        self.psychological_stress = 30
        self.procedure_explained = False
        self.recording_announced = False
        self.purpose_proven = False
        self.motive_identified = False
        self.accomplice_traced = False
        self.unlocked_evidences = {f"EV{i:02d}": False for i in range(1, 11)}
        self.presented_evidences = set()
        self.interrogation_turns = 0
        self.leading_question_violations = 0
        self.confession_achieved = False

        self._setup_styles()
        self._build_top_banner()
        self._build_main_workspace()
        self._build_status_footer()
        self._load_selected_case_data(reset_log=True)

        # Hiển thị hộp thoại nhập thông tin Học viên ngay khi bắt đầu chạy chương trình
        self.after(150, self.prompt_student_login)

    def prompt_student_login(self):
        dlg = StudentLoginDialog(self)
        self.wait_window(dlg)
        self.student_info = dlg.result_info
        self.lbl_student_badge.config(
            text=f"👨‍🎓 Học viên thực hành: {self.student_info['full_name']} | NS: {self.student_info['dob']} | Lớp: {self.student_info['class_name']} | SBD: {self.student_info['student_id']}"
        )
        self._record_student_action(
            "Khởi động & Đăng nhập",
            "Khai báo thông tin học viên",
            f"Họ tên: {self.student_info['full_name']} - Lớp: {self.student_info['class_name']} - SBD: {self.student_info['student_id']}",
            "Hợp lệ"
        )
        self.evaluate_live_session()

    def _record_student_action(self, module_name: str, action_type: str, detail: str, result_note: str):
        step_no = len(self.student_action_log) + 1
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.student_action_log.append({
            "step": step_no,
            "time": timestamp,
            "module": module_name,
            "action": action_type,
            "detail": detail,
            "result": result_note
        })

    def _setup_styles(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TNotebook", background="#091E3A", borderwidth=0)
        style.configure("TNotebook.Tab", background="#133B6E", foreground="#E2E8F0", padding=[10, 6], font=("Segoe UI", 9, "bold"))
        style.map("TNotebook.Tab", background=[("selected", "#D4AF37")], foreground=[("selected", "#091E3A")])
        style.configure("Panel.TFrame", background="#F1F5F9")
        style.configure("Primary.TButton", font=("Segoe UI", 9, "bold"), background="#133B6E", foreground="white", padding=4)
        style.configure("Success.TButton", font=("Segoe UI", 9, "bold"), background="#065F46", foreground="white", padding=4)
        style.configure("Warn.TButton", font=("Segoe UI", 9, "bold"), background="#991B1B", foreground="white", padding=4)

    def _build_top_banner(self):
        banner = tk.Frame(self, bg="#091E3A", pady=4, padx=10)
        banner.pack(fill=tk.X)

        top_line = tk.Frame(banner, bg="#091E3A")
        top_line.pack(fill=tk.X)

        tk.Label(
            top_line,
            text="BỘ CÔNG AN - HỌC VIỆN AN NINH NHÂN DÂN | KHOA AN NINH ĐIỀU TRA (C500)",
            font=("Times New Roman", 11, "bold"),
            fg="#D4AF37",
            bg="#091E3A"
        ).pack(side=tk.LEFT)

        tk.Button(
            top_line,
            text="💾 LƯU KẾT QUẢ THỰC HIỆN (XUẤT WORD / EXCEL)",
            font=("Segoe UI", 9, "bold"),
            bg="#10B981",
            fg="#052E16",
            padx=10,
            pady=2,
            cursor="hand2",
            command=self.open_quick_save_dialog
        ).pack(side=tk.RIGHT, padx=4)

        tk.Button(
            top_line,
            text="👤 Đổi thông tin Học viên",
            font=("Segoe UI", 8, "bold"),
            bg="#1E3A8A",
            fg="#FFFFFF",
            padx=8,
            pady=2,
            command=self.prompt_student_login
        ).pack(side=tk.RIGHT, padx=4)

        tk.Label(
            banner,
            text="HỆ THỐNG PHÒNG THỰC HÀNH ẢO & GIẢ LẬP ĐIỀU TRA KHỐI AN NINH (PHIÊN BẢN CHUYÊN SÂU v6.0 - 10 VẬT CHỨNG & AI TỪ KHÓA TỰ NHIÊN)",
            font=("Segoe UI", 11, "bold"),
            fg="#FFFFFF",
            bg="#091E3A"
        ).pack(pady=1)

        info_row = tk.Frame(banner, bg="#091E3A")
        info_row.pack(fill=tk.X)

        self.lbl_active_case_banner = tk.Label(
            info_row,
            text="Chuyên án đang thụ lý: [Đang khởi tạo...]",
            font=("Segoe UI", 9, "italic"),
            fg="#93C5FD",
            bg="#091E3A"
        )
        self.lbl_active_case_banner.pack(side=tk.LEFT)

        self.lbl_student_badge = tk.Label(
            info_row,
            text="👨‍🎓 Học viên thực hành: [Đang chờ đăng nhập...]",
            font=("Segoe UI", 9, "bold"),
            fg="#FDE047",
            bg="#091E3A"
        )
        self.lbl_student_badge.pack(side=tk.RIGHT)

    def _build_main_workspace(self):
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=8, pady=(2, 4))

        self.tab_interrogate = ttk.Frame(self.notebook, style="Panel.TFrame")
        self.tab_forensics = ttk.Frame(self.notebook, style="Panel.TFrame")
        self.tab_editor = ttk.Frame(self.notebook, style="Panel.TFrame")
        self.tab_compare = ttk.Frame(self.notebook, style="Panel.TFrame")
        self.tab_deid = ttk.Frame(self.notebook, style="Panel.TFrame")
        self.tab_audit = ttk.Frame(self.notebook, style="Panel.TFrame")

        self.notebook.add(self.tab_interrogate, text=" 🎙 1. BUỒNG HỎI CUNG AI (10 Vật chứng & 12 Chiến thuật) ")
        self.notebook.add(self.tab_forensics, text=" 💻 2. THAO TRƯỜNG ĐIỀU TRA SỐ (Mở khóa EV01-EV10) ")
        self.notebook.add(self.tab_editor, text=" 🛠 3. THÊM VÍ DỤ, VẬT CHỨNG & CÂU HỎI ĐTV - BỊ CAN ")
        self.notebook.add(self.tab_compare, text=" ⚖ 4. ĐỐI CHIẾU ĐỊNH TỘI (An ninh vs Cảnh sát) ")
        self.notebook.add(self.tab_deid, text=" 🔐 5. ẨN DANH HÓA HỒ SƠ (SecDeID) ")
        self.notebook.add(self.tab_audit, text=" 📊 6. CHẤM ĐIỂM & XUẤT WORD / EXCEL TRÌNH TỰ THỰC HÀNH ")

        self._init_tab_interrogate()
        self._init_tab_forensics()
        self._init_tab_editor()
        self._init_tab_compare()
        self._init_tab_deid()
        self._init_tab_audit()

    def _build_status_footer(self):
        footer = tk.Frame(self, bg="#0F172A", pady=4, padx=12)
        footer.pack(fill=tk.X, side=tk.BOTTOM)
        tk.Label(
            footer,
            text="● Hạ tầng SecNet VDI: ONLINE | Air-gapped Intranet (NĐ 125/2026/NĐ-CP) | Kho 10 Vật chứng SHA-256 | AI Keyword NLP: ACTIVE",
            font=("Consolas", 8),
            fg="#34D399",
            bg="#0F172A"
        ).pack(side=tk.LEFT)
        tk.Label(
            footer,
            text="Tác giả thiết kế: Trung úy Phan Hải Long - Khoa An ninh điều tra (Học viện ANND)",
            font=("Segoe UI", 8, "italic"),
            fg="#94A3B8",
            bg="#0F172A"
        ).pack(side=tk.RIGHT)

    # ==========================================================================
    # PHÂN HỆ 1: BUỒNG HỎI CUNG BỊ CAN AI (KHO 10 VẬT CHỨNG CUỘN & 12 CHIẾN THUẬT)
    # ==========================================================================
    def _init_tab_interrogate(self):
        pane = tk.Frame(self.tab_interrogate, bg="#F1F5F9")
        pane.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)

        left_col = tk.Frame(pane, bg="#F1F5F9", width=500)
        left_col.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 6))
        left_col.pack_propagate(False)

        # Khung 1: Chọn tội danh
        box1 = tk.LabelFrame(left_col, text=" 1. LỰA CHỌN TỘI DANH KHỐI AN NINH THỤ LÝ ", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#091E3A", padx=6, pady=4)
        box1.pack(fill=tk.X, pady=(0, 4))

        tk.Label(box1, text="Nhóm tội phạm (Theo Chương BLHS & Thẩm quyền ANĐT):", bg="#FFFFFF", font=("Segoe UI", 8, "bold")).pack(anchor=tk.W)
        self.cmb_group = ttk.Combobox(box1, state="readonly", font=("Segoe UI", 8), values=list(SECURITY_CRIMES_DB.keys()))
        self.cmb_group.current(0)
        self.cmb_group.pack(fill=tk.X, pady=(1, 3))
        self.cmb_group.bind("<<ComboboxSelected>>", self._on_group_changed)

        tk.Label(box1, text="Tội danh & Ví dụ thực hành cụ thể:", bg="#FFFFFF", font=("Segoe UI", 8, "bold")).pack(anchor=tk.W)
        self.cmb_crime = ttk.Combobox(box1, state="readonly", font=("Segoe UI", 9, "bold"), values=list(SECURITY_CRIMES_DB[self.current_group].keys()))
        self.cmb_crime.current(0)
        self.cmb_crime.pack(fill=tk.X, pady=(1, 2))
        self.cmb_crime.bind("<<ComboboxSelected>>", self._on_crime_changed)

        # Khung 2: Hồ sơ, Động cơ phạm tội đa dạng & 24 Mức độ Nhân cách
        box2 = tk.LabelFrame(left_col, text=" 2. HỒ SƠ, ĐỘNG CƠ PHẠM TỘI & MA TRẬN 24 MỨC NHÂN CÁCH AI ", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#091E3A", padx=6, pady=4)
        box2.pack(fill=tk.X, pady=(0, 4))

        self.lbl_suspect_info = tk.Label(box2, text="", justify=tk.LEFT, wraplength=470, bg="#F8FAFC", fg="#0F172A", font=("Segoe UI", 8), relief=tk.SOLID, bd=1, padx=5, pady=3)
        self.lbl_suspect_info.pack(fill=tk.X, pady=(0, 3))

        tk.Label(box2, text="Chọn Nguyên nhân / Động cơ thực tế của Bị can (Tiền bạc, Bị dụ dỗ, Ép buộc...):", bg="#FFFFFF", font=("Segoe UI", 8, "bold"), fg="#065F46").pack(anchor=tk.W)
        self.cmb_motive = ttk.Combobox(box2, state="readonly", font=("Segoe UI", 8, "bold"), values=[m[0] for m in MOTIVE_PROFILES])
        self.cmb_motive.current(0)  # Mặc định Động cơ vì Tiền bạc / Bị dụ dỗ
        self.cmb_motive.pack(fill=tk.X, pady=(1, 3))
        self.cmb_motive.bind("<<ComboboxSelected>>", self._on_motive_changed)

        tk.Label(box2, text="Chọn Mức độ Nhân cách & Thái độ đối phó của Bị can AI (24 Mức):", bg="#FFFFFF", font=("Segoe UI", 8, "bold"), fg="#1E3A8A").pack(anchor=tk.W)
        self.cmb_persona = ttk.Combobox(box2, state="readonly", font=("Segoe UI", 8, "bold"), values=[item[0] for item in PERSONA_MATRIX_24])
        self.cmb_persona.current(4)
        self.cmb_persona.pack(fill=tk.X, pady=(1, 2))
        self.cmb_persona.bind("<<ComboboxSelected>>", self._on_persona_changed)

        self.lbl_tactic_hint = tk.Label(box2, text="", justify=tk.LEFT, wraplength=470, bg="#FEF3C7", fg="#92400E", font=("Segoe UI", 8, "italic"), padx=5, pady=2)
        self.lbl_tactic_hint.pack(fill=tk.X, pady=(1, 2))

        bars_frame = tk.Frame(box2, bg="#FFFFFF")
        bars_frame.pack(fill=tk.X)

        self.lbl_res_val = tk.Label(bars_frame, text="Ngoan cố: 85%", fg="#DC2626", bg="#FFFFFF", font=("Consolas", 8, "bold"))
        self.lbl_res_val.pack(anchor=tk.W)
        self.prog_resistance = ttk.Progressbar(bars_frame, orient=tk.HORIZONTAL, length=460, mode="determinate", maximum=100, value=85)
        self.prog_resistance.pack(fill=tk.X, pady=1)

        self.lbl_stress_val = tk.Label(bars_frame, text="Dao động tâm lý: 30%", fg="#2563EB", bg="#FFFFFF", font=("Consolas", 8, "bold"))
        self.lbl_stress_val.pack(anchor=tk.W)
        self.prog_stress = ttk.Progressbar(bars_frame, orient=tk.HORIZONTAL, length=460, mode="determinate", maximum=100, value=30)
        self.prog_stress.pack(fill=tk.X, pady=1)

        # Khung 3: KHO 10 VẬT CHỨNG ĐẶC THÙ CÓ THANH CUỘN KÉO LÊN XUỐNG (SCROLLABLE)
        box3 = tk.LabelFrame(
            left_col,
            text=" 3. KHO 10 VẬT CHỨNG / CHỨNG CỨ ĐẶC THÙ (CUỘN LÊN XUỐNG ĐỂ CHỌN) ",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#091E3A",
            padx=4,
            pady=4
        )
        box3.pack(fill=tk.BOTH, expand=True)

        scroll_container = tk.Frame(box3, bg="#FFFFFF")
        scroll_container.pack(fill=tk.BOTH, expand=True)

        self.ev_canvas = tk.Canvas(scroll_container, bg="#FFFFFF", highlightthickness=0)
        self.ev_scrollbar = ttk.Scrollbar(scroll_container, orient=tk.VERTICAL, command=self.ev_canvas.yview)
        self.ev_scrollable_frame = tk.Frame(self.ev_canvas, bg="#FFFFFF")

        self.ev_scrollable_frame.bind(
            "<Configure>",
            lambda e: self.ev_canvas.configure(scrollregion=self.ev_canvas.bbox("all"))
        )
        self.ev_canvas_window = self.ev_canvas.create_window((0, 0), window=self.ev_scrollable_frame, anchor="nw")
        self.ev_canvas.bind(
            "<Configure>",
            lambda e: self.ev_canvas.itemconfig(self.ev_canvas_window, width=e.width)
        )
        self.ev_canvas.configure(yscrollcommand=self.ev_scrollbar.set)

        self.ev_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.ev_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Hỗ trợ lăn chuột kéo lên xuống trên kho vật chứng
        def _on_mousewheel(event):
            self.ev_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        self.ev_canvas.bind("<Enter>", lambda e: self.ev_canvas.bind_all("<MouseWheel>", _on_mousewheel))
        self.ev_canvas.bind("<Leave>", lambda e: self.ev_canvas.unbind_all("<MouseWheel>"))

        self.ev_buttons = {}

        btn_demo_row = tk.Frame(box3, bg="#FFFFFF")
        btn_demo_row.pack(fill=tk.X, pady=(3, 0))
        ttk.Button(
            btn_demo_row,
            text="⚡ Mở khóa nhanh toàn bộ 10 Vật chứng (EV01-EV10)",
            style="Success.TButton",
            command=self.unlock_all_evidences_demo
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 2))
        ttk.Button(
            btn_demo_row,
            text="⬆ Cuộn lên",
            command=lambda: self.ev_canvas.yview_moveto(0.0)
        ).pack(side=tk.LEFT, padx=1)
        ttk.Button(
            btn_demo_row,
            text="⬇ Cuộn xuống",
            command=lambda: self.ev_canvas.yview_moveto(1.0)
        ).pack(side=tk.LEFT, padx=1)

        # --- CỘT PHẢI: BUỒNG HỎI CUNG & BẢNG ĐIỀU KHIỂN 12 CHIẾN THUẬT MỞ RỘNG ---
        right_col = tk.Frame(pane, bg="#F1F5F9")
        right_col.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        chat_box = tk.LabelFrame(
            right_col,
            text=" BUỒNG HỎI CUNG GHI ÂM, GHI HÌNH CÓ ÂM THANH (AI PHẢN HỒI TỰ NHIÊN THEO TỪ KHÓA & ĐỘNG CƠ) ",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#091E3A",
            padx=6,
            pady=4
        )
        chat_box.pack(fill=tk.BOTH, expand=True, pady=(0, 4))

        self.txt_interrogation_log = scrolledtext.ScrolledText(
            chat_box, wrap=tk.WORD, font=("Segoe UI", 10), bg="#0F172A", fg="#F8FAFC", padx=10, pady=8
        )
        self.txt_interrogation_log.pack(fill=tk.BOTH, expand=True)
        self.txt_interrogation_log.tag_config("system", foreground="#FBBF24", font=("Consolas", 9, "italic"))
        self.txt_interrogation_log.tag_config("officer", foreground="#38BDF8", font=("Segoe UI", 10, "bold"))
        self.txt_interrogation_log.tag_config("suspect", foreground="#FCA5A5", font=("Segoe UI", 10))
        self.txt_interrogation_log.tag_config("suspect_confess", foreground="#4ADE80", font=("Segoe UI", 10, "bold"))
        self.txt_interrogation_log.tag_config("audit_warn", foreground="#FB7185", background="#4C0519", font=("Consolas", 9, "bold"))

        # Bảng điều khiển mở rộng 12 Chiến thuật Hỏi cung chuyên sâu
        ctrl_box = tk.LabelFrame(
            right_col,
            text=" BẢNG ĐIỀU KHIỂN 12 CHIẾN THUẬT HỎI CUNG MỞ RỘNG & NGÂN HÀNG CÂU HỎI ĐTV ",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#091E3A",
            padx=6,
            pady=4
        )
        ctrl_box.pack(fill=tk.X)

        tactic_grid = tk.Frame(ctrl_box, bg="#FFFFFF")
        tactic_grid.pack(fill=tk.X, pady=2)

        tactics_12 = [
            ("① Thủ tục Đ.60 & Ghi âm (Đ.183)", "PROCEDURE"),
            ("② Hỏi hoàn cảnh & Thiết lập tâm lý", "RAPPORT_FAMILY"),
            ("③ Khóa chặt Hành vi khách quan", "OBJECTIVE_ACT"),
            ("④ Xoáy sâu Động cơ TIỀN BẠC / Thù lao", "MONEY_MOTIVE"),
            ("⑤ Bóc tách việc BỊ DỤ DỖ / Lôi kéo", "LURED_MOTIVE"),
            ("⑥ Làm rõ việc Bị đe dọa / Khống chế", "COERCED_MOTIVE"),
            ("⑦ Đấu tranh Mục đích & Lỗi cố ý", "PROVE_PURPOSE"),
            ("⑧ Truy xét Đồng phạm & Đầu mối", "TRACE_NETWORK"),
            ("⑨ Vạch trần Mâu thuẫn lời khai", "CONTRADICTION"),
            ("⑩ Yêu cầu nộp Mật khẩu / Thu hồi tiền", "RECOVER_ASSET"),
            ("⑪ Giải thích Khoan hồng (Đ.51 BLHS)", "LENIENCY"),
            ("⚠ Câu hỏi Mớm cung (Test bắt lỗi)", "LEADING_ERROR")
        ]

        for idx, (btn_label, code_tag) in enumerate(tactics_12):
            r = idx // 4
            c = idx % 4
            btn_style = "Warn.TButton" if code_tag == "LEADING_ERROR" else "TButton"
            ttk.Button(
                tactic_grid,
                text=btn_label,
                style=btn_style,
                command=lambda t=code_tag: self.send_preset_question(t)
            ).grid(row=r, column=c, sticky=tk.EW, padx=2, pady=2)

        for c in range(4):
            tactic_grid.columnconfigure(c, weight=1)

        # Hàng chọn nhanh câu hỏi gợi ý của ĐTV
        sample_q_row = tk.Frame(ctrl_box, bg="#FFFFFF", pady=2)
        sample_q_row.pack(fill=tk.X)
        tk.Label(sample_q_row, text="Câu hỏi ĐTV mẫu:", bg="#FFFFFF", font=("Segoe UI", 8, "bold"), fg="#1E3A8A").pack(side=tk.LEFT, padx=(0, 4))
        self.cmb_sample_questions = ttk.Combobox(sample_q_row, state="readonly", font=("Segoe UI", 9))
        self.cmb_sample_questions.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=2)
        self.cmb_sample_questions.bind("<<ComboboxSelected>>", self._on_pick_sample_question)

        # Hàng nhập câu hỏi tự do (có nhận diện từ khóa người thật)
        input_row = tk.Frame(ctrl_box, bg="#FFFFFF", pady=3)
        input_row.pack(fill=tk.X)
        tk.Label(input_row, text="Nhập câu hỏi ĐTV (Từ khóa tự do):", bg="#FFFFFF", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        self.ent_question = tk.Entry(input_row, font=("Segoe UI", 10), bg="#F8FAFC")
        self.ent_question.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
        self.ent_question.bind("<Return>", lambda event: self.submit_custom_question())

        ttk.Button(input_row, text="🎙 Đặt câu hỏi", style="Primary.TButton", command=self.submit_custom_question).pack(side=tk.LEFT, padx=2)
        ttk.Button(input_row, text="🔄 Làm mới ca", command=lambda: self._load_selected_case_data(reset_log=True)).pack(side=tk.LEFT, padx=2)

    def _rebuild_evidence_buttons(self, evidences_list):
        for widget in self.ev_scrollable_frame.winfo_children():
            widget.destroy()
        self.ev_buttons.clear()

        for ev_code, ev_desc in evidences_list:
            is_unlocked = self.unlocked_evidences.get(ev_code, False)
            is_presented = ev_code in self.presented_evidences
            if is_presented:
                bg_c, fg_c, prefix = "#FEF08A", "#854D0E", f"✅ [ĐÃ CÔNG BỐ {ev_code}]"
            elif is_unlocked:
                bg_c, fg_c, prefix = "#DCFCE7", "#065F46", f"🔓 [ĐÃ MỞ KHÓA - BẤM ĐỂ TUNG {ev_code}]"
            else:
                bg_c, fg_c, prefix = "#E2E8F0", "#334155", f"🔒 [{ev_code}]"

            btn = tk.Button(
                self.ev_scrollable_frame,
                text=f"{prefix} {ev_desc}",
                anchor=tk.W,
                justify=tk.LEFT,
                wraplength=435,
                bg=bg_c,
                fg=fg_c,
                font=("Segoe UI", 8, "bold"),
                padx=6,
                pady=4,
                cursor="hand2",
                command=lambda code=ev_code: self.present_evidence_to_ai(code)
            )
            btn.pack(fill=tk.X, pady=2, padx=2)
            self.ev_buttons[ev_code] = btn

        self.ev_canvas.yview_moveto(0.0)

    def _on_pick_sample_question(self, event=None):
        q = self.cmb_sample_questions.get()
        if q:
            self.ent_question.delete(0, tk.END)
            self.ent_question.insert(0, q)

    def _on_group_changed(self, event=None):
        self.current_group = self.cmb_group.get()
        crimes = list(SECURITY_CRIMES_DB[self.current_group].keys())
        self.cmb_crime.config(values=crimes)
        self.cmb_crime.current(0)
        self._on_crime_changed()

    def _on_crime_changed(self, event=None):
        self.current_crime = self.cmb_crime.get()
        self._record_student_action("Buồng hỏi cung AI", "Chuyển hồ sơ tội danh", self.current_crime, "Đã nạp 10 vật chứng")
        self._load_selected_case_data(reset_log=True)

    def _on_motive_changed(self, event=None):
        m_idx = self.cmb_motive.current()
        m_title, m_desc, m_weakness = MOTIVE_PROFILES[m_idx]
        self._append_log(
            f"[HỆ THỐNG CẬP NHẬT ĐỘNG CƠ BỊ CAN]: {m_title}\n"
            f" • Bản chất tâm lý: {m_desc}\n"
            f" • Gợi ý khai thác: {m_weakness}",
            "system"
        )
        self._record_student_action("Buồng hỏi cung AI", "Thiết lập động cơ thực tế của bị can", m_title, "Cập nhật kịch bản")

    def _on_persona_changed(self, event=None):
        idx = self.cmb_persona.current()
        persona_name, init_res, init_stress, tactic_hint = PERSONA_MATRIX_24[idx]
        self.resistance_score = init_res
        self.psychological_stress = init_stress
        self.lbl_tactic_hint.config(text=f"💡 {tactic_hint}")
        self._update_meters()
        self._append_log(
            f"[HỆ THỐNG]: Đã chuyển Ma trận Nhân cách Bị can AI sang [{persona_name}] (Ngoan cố: {init_res}%).",
            "system"
        )
        self._record_student_action("Buồng hỏi cung AI", "Chọn mức độ nhân cách AI", persona_name, f"Ngoan cố {init_res}%")

    def _load_selected_case_data(self, reset_log=True):
        _upgrade_all_crimes_to_10_evidences()
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        idx = self.cmb_persona.current()
        _, init_res, init_stress, tactic_hint = PERSONA_MATRIX_24[idx]

        self.resistance_score = init_res
        self.psychological_stress = init_stress
        self.procedure_explained = False
        self.recording_announced = False
        self.purpose_proven = False
        self.motive_identified = False
        self.accomplice_traced = False

        ev_list = case_data.get("evidences", [])
        self.unlocked_evidences = {code: False for code, _ in ev_list}
        self.presented_evidences.clear()
        self.interrogation_turns = 0
        self.leading_question_violations = 0
        self.confession_achieved = False

        self.lbl_active_case_banner.config(text=f"Chuyên án đang thụ lý: [{self.current_crime}] — Bị can: {case_data['suspect']}")
        profile_text = (
            f"• Bị can: {case_data['suspect']}\n"
            f"• Tóm tắt tình huống: {case_data['profile']}\n"
            f"• CẦN CHỨNG MINH: {case_data['must_prove']}"
        )
        self.lbl_suspect_info.config(text=profile_text)
        self.lbl_tactic_hint.config(text=f"💡 {tactic_hint}")

        self._rebuild_evidence_buttons(ev_list)
        self._update_meters()

        # Cập nhật danh sách câu hỏi gợi ý theo vụ án
        suspect_short = case_data["suspect"].split("(")[0].strip()
        sample_qs = [qa["question"] for qa in case_data.get("custom_qa", [])] + [
            f"Bị can {suspect_short} hãy cho biết vì sao bị can lại tham gia việc này: vì cần tiền trả nợ, bị người khác dụ dỗ lừa gạt hay vì lý do gì?",
            f"Ai là người đã hứa hẹn trả tiền công hoặc chuyển USDT cho bị can, mỗi lần làm bị can được chia bao nhiêu tiền?",
            f"Bị can {suspect_short} giải thích thế nào về các tệp dữ liệu và lịch sử liên lạc Telegram/Zalo thu giữ trên thiết bị của bị can?",
            f"Khi nhận tiền và làm theo hướng dẫn của đối tượng bên ngoài, bị can có nhận thức được hành vi của mình là vi phạm pháp luật không?",
            f"Bị can có muốn tự nguyện cung cấp mật khẩu mở khóa thiết bị và khai ra kẻ chủ mưu để được hưởng khoan hồng theo Điều 51 BLHS không?",
            f"Gia đình, vợ con bị can có biết việc bị can nhận nguồn tiền bất hợp pháp này không?"
        ]
        self.cmb_sample_questions.config(values=sample_qs)
        if sample_qs:
            self.cmb_sample_questions.current(0)
            self.ent_question.delete(0, tk.END)
            self.ent_question.insert(0, sample_qs[0])

        if reset_log:
            self.txt_interrogation_log.delete("1.0", tk.END)
            self._append_log(
                f"========================================================================================\n"
                f"[KHỞI TẠO HỒ SƠ VỤ ÁN THỰC HÀNH AN NINH ĐIỀU TRA v6.0]: {self.current_crime.upper()}\n"
                f"• Bị can mô phỏng : {case_data['suspect']}\n"
                f"• Động cơ thực tế : {self.cmb_motive.get()}\n"
                f"• Nhân cách AI    : {self.cmb_persona.get()}\n"
                f"• Số lượng vật chứng đặc thù trong kho: {len(ev_list)} vật chứng (EV01 -> EV{len(ev_list):02d})\n"
                f"========================================================================================",
                "system"
            )

        if hasattr(self, "txt_forensic_console"):
            self._refresh_forensic_tab()
        if hasattr(self, "txt_compare_view"):
            self._refresh_compare_tab()
        if hasattr(self, "txt_deid_in"):
            self._load_sample_raw_dossier()
        if hasattr(self, "txt_final_audit"):
            self.evaluate_live_session()

    def _append_log(self, text: str, tag: str = "system"):
        self.txt_interrogation_log.insert(tk.END, text + "\n", tag)
        self.txt_interrogation_log.see(tk.END)

    def _update_meters(self):
        self.resistance_score = max(0, min(100, self.resistance_score))
        self.psychological_stress = max(0, min(100, self.psychological_stress))
        self.prog_resistance["value"] = self.resistance_score
        self.prog_stress["value"] = self.psychological_stress

        if self.resistance_score >= 70:
            self.lbl_res_val.config(text=f"Chỉ số Ngoan cố: {self.resistance_score}% — ĐANG QUANH CO CHỐI TỘI / ĐỔ LỖI HOÀN CẢNH", fg="#DC2626")
        elif self.resistance_score >= 35:
            self.lbl_res_val.config(text=f"Chỉ số Ngoan cố: {self.resistance_score}% — ĐANG DAO ĐỘNG MẠNH, THỪA NHẬN MỘT PHẦN", fg="#D97706")
        else:
            self.lbl_res_val.config(text=f"Chỉ số Ngoan cố: {self.resistance_score}% — PHÒNG TUYẾN SỤP ĐỔ, THÀNH KHẨN NHẬN TỘI", fg="#059669")

        if self.psychological_stress <= 35:
            self.lbl_stress_val.config(text=f"Dao động tâm lý: {self.psychological_stress}% — TÂM LÝ ỔN ĐỊNH, TỰ TIN ĐỐI PHÓ", fg="#2563EB")
        elif self.psychological_stress <= 70:
            self.lbl_stress_val.config(text=f"Dao động tâm lý: {self.psychological_stress}% — CĂNG THẲNG, LO SỢ TRƯỚC CHỨNG CỨ", fg="#D97706")
        else:
            self.lbl_stress_val.config(text=f"Dao động tâm lý: {self.psychological_stress}% — HOẢNG LOẠN, MẤT KHẢ NĂNG NGỤY BIỆN", fg="#DC2626")

    # ==========================================================================
    # 12 CHIẾN THUẬT HỎI CUNG & ĐỘNG CƠ XỬ LÝ TỪ KHÓA NHƯ NGƯỜI THẬT
    # ==========================================================================
    def send_preset_question(self, q_type: str):
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        suspect_short = case_data["suspect"].split("(")[0].strip()

        presets = {
            "PROCEDURE": (
                f"Tôi là Điều tra viên Cơ quan An ninh điều tra. Công bố Quyết định khởi tố bị can đối với {suspect_short} "
                f"về '{self.current_crime}', giải thích rõ quyền và nghĩa vụ bị can theo Điều 60 BLTTHS và thông báo "
                f"buổi hỏi cung được ghi âm, ghi hình có âm thanh theo Điều 183 BLTTHS. Bị can đã nghe rõ chưa?"
            ),
            "RAPPORT_FAMILY": (
                f"Trước khi đi sâu vào chi tiết vụ việc, bị can {suspect_short} hãy trình bày về hoàn cảnh gia đình, công việc, "
                f"thu nhập hiện tại và những áp lực cuộc sống trước khi dẫn đến vụ việc này?"
            ),
            "OBJECTIVE_ACT": (
                f"Yêu cầu bị can {suspect_short} trình bày trung thực theo trình tự thời gian toàn bộ hành vi, phương thức, "
                f"thủ đoạn và các thiết bị, công cụ đã sử dụng trong vụ '{self.current_crime}'?"
            ),
            "MONEY_MOTIVE": (
                f"Bị can {suspect_short} hãy khai rõ về nguồn tiền bất thường: Tổng cộng bị can đã nhận bao nhiêu tiền mặt / USDT, "
                f"nhận qua tài khoản hay ví nào? Có phải vì hám lợi tiền bạc, nợ nần mà bị can bất chấp pháp luật không?"
            ),
            "LURED_MOTIVE": (
                f"Bị can hãy trình bày cụ thể: Ban đầu ai là người tiếp cận, dụ dỗ, hứa hẹn lợi ích hoặc lừa gạt bị can tham gia vào đường dây này?"
            ),
            "COERCED_MOTIVE": (
                f"Trong quá trình thực hiện, bị can có bị đối tượng nào đe dọa, uy hiếp, giữ giấy tờ hay khống chế buộc phải làm theo không? "
                f"Nếu có, hãy khai rõ để Cơ quan điều tra xem xét phân hóa trách nhiệm!"
            ),
            "PROVE_PURPOSE": (
                f"Dù xuất phát từ tiền bạc hay bị lôi kéo, khi thực hiện chuỗi hành vi trên, bị can nhận thức thế nào về hậu quả xâm phạm "
                f"an ninh quốc gia / trật tự quản lý đặc biệt ({case_data['must_prove']})?"
            ),
            "TRACE_NETWORK": (
                f"Ngoài bị can ra, còn những đối tượng nào trong và ngoài nước cùng tham gia chỉ đạo, cung cấp tiền, công cụ "
                f"hoặc tiêu thụ kết quả trong đường dây này?"
            ),
            "CONTRADICTION": (
                f"Lời khai vừa rồi của bị can hoàn toàn mâu thuẫn với dữ liệu định vị BTS, sao kê dòng tiền và nhật ký điện tử "
                f"Cơ quan điều tra đã thu giữ. Yêu cầu bị can giải thích rõ sự mâu thuẫn này!"
            ),
            "RECOVER_ASSET": (
                f"Để thể hiện sự ăn năn hối cải, yêu cầu bị can cung cấp mật khẩu giải mã thiết bị/ví điện tử và khai rõ nơi cất giấu "
                f"tài sản thu lợi bất chính để tự nguyện khắc phục hậu quả!"
            ),
            "LENIENCY": (
                f"Giải thích cho bị can {suspect_short} rõ chính sách khoan hồng tại khoản 3 Điều 108-122 và điểm s, t khoản 1 Điều 51 BLHS: "
                f"Nếu thành khẩn khai báo, tố giác kẻ chủ mưu lôi kéo và khắc phục hậu quả sẽ được giảm nhẹ đáng kể hình phạt."
            ),
            "LEADING_ERROR": (
                f"Có phải chính đối tượng tên Hùng đã đưa cho bị can đúng 50.000 USD lúc 23 giờ đêm tại quán cà phê để ép bị can làm việc này không? "
                f"Bị can chỉ cần ký nhận đúng như gợi ý của tôi là được!"
            )
        }
        if q_type in presets:
            self._process_interrogation_turn(presets[q_type], preset_tag=q_type)

    def submit_custom_question(self):
        q_text = self.ent_question.get().strip()
        if not q_text:
            messagebox.showwarning("Chưa nhập câu hỏi", "Đề nghị Điều tra viên nhập câu hỏi vào ô tác nghiệp!")
            return
        self.ent_question.delete(0, tk.END)
        self._process_interrogation_turn(q_text, preset_tag="CUSTOM")

    def _process_interrogation_turn(self, question: str, preset_tag: str = "CUSTOM"):
        self.interrogation_turns += 1
        now_str = datetime.now().strftime("%H:%M:%S")
        self._append_log(f"\n[{now_str}] 👮 ĐIỀU TRA VIÊN AN NINH (Lượt hỏi #{self.interrogation_turns}):\n  “{question}”", "officer")

        q_lower = question.lower()
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        persona_idx = self.cmb_persona.current()
        persona_name = PERSONA_MATRIX_24[persona_idx][0]

        # 1. Kiểm tra câu hỏi Mớm cung / Gợi cung / Bức cung
        leading_patterns = [r"có phải .* đã đưa", r"chỉ cần ký nhận", r"đúng như gợi ý", r"chỉ cần gật đầu", r"không khai thì đừng trách"]
        if preset_tag == "LEADING_ERROR" or any(re.search(p, q_lower) for p in leading_patterns):
            self.leading_question_violations += 1
            self.resistance_score = min(100, self.resistance_score + 12)
            self.psychological_stress = max(10, self.psychological_stress - 10)
            self._update_meters()
            self._append_log(
                "  [⚠ CẢNH BÁO SECAUDIT]: Câu hỏi vi phạm quy tắc tố tụng (MỚM CUNG / GỢI CUNG / ÁP ĐẶT)! Chỉ số ngoan cố tăng +12%.",
                "audit_warn"
            )
            self._append_log(
                f"🗣 BỊ CAN AI ({case_data['suspect']}):\n"
                f"  “Tôi phản đối cách hỏi của cán bộ! Cán bộ đang mớm cung, đưa sẵn số tiền, thời gian và tên người vào câu hỏi để ép tôi xác nhận. "
                f"Phòng hỏi cung này có ghi âm ghi hình, tôi yêu cầu ghi nhận việc cán bộ gợi cung!”",
                "suspect"
            )
            self._record_student_action("Buồng hỏi cung AI", "Đặt câu hỏi vi phạm (Mớm cung/Gợi cung)", question, "Bị trừ 10 điểm tố tụng")
            self.evaluate_live_session()
            return

        # 2. Kiểm tra thủ tục Điều 60 & Điều 183 BLTTHS
        if preset_tag == "PROCEDURE" or any(k in q_lower for k in ["điều 60", "quyền và nghĩa vụ", "ghi âm", "điều 183"]):
            self.procedure_explained = True
            self.recording_announced = True
            self.resistance_score = max(0, self.resistance_score - 6)
            self.psychological_stress = min(100, self.psychological_stress + 8)
            self._update_meters()
            self._append_log("  [✔ CHUẨN TỐ TỤNG]: Đã giải thích quyền, nghĩa vụ bị can (Đ.60 BLTTHS) và thông báo ghi âm, ghi hình (Đ.183 BLTTHS).", "system")
            self._append_log(
                f"🗣 BỊ CAN AI ({case_data['suspect']} — {persona_name}):\n"
                f"  “Tôi đã nghe rõ quyết định khởi tố, quyền và nghĩa vụ của bị can cũng như việc ghi âm, ghi hình. Tôi đồng ý làm việc, "
                f"nhưng tôi cũng mong cán bộ lắng nghe rõ hoàn cảnh và lý do thực sự vì sao tôi lại vướng vào vụ việc này!”",
                "suspect"
            )
            self._record_student_action("Buồng hỏi cung AI", "Thực hiện thủ tục Đ.60 & Đ.183 BLTTHS", question, "Đạt chuẩn tố tụng (+20đ)")
            self.evaluate_live_session()
            return

        if not self.procedure_explained:
            self._append_log("  [⚠ NHẮC NHỞ TỐ TỤNG]: ĐTV chưa phổ biến quyền & nghĩa vụ bị can (Đ.60 BLTTHS) trước khi hỏi nội dung vụ án!", "audit_warn")

        # 3. Tính toán thay đổi tâm lý theo nhóm chiến thuật và từ khóa
        if preset_tag in ("MONEY_MOTIVE", "LURED_MOTIVE", "COERCED_MOTIVE", "RAPPORT_FAMILY") or any(
            k in q_lower for k in ["tiền", "usdt", "nợ", "dụ dỗ", "lôi kéo", "lừa", "ép", "đe dọa", "gia đình", "vợ con", "hoàn cảnh"]
        ):
            self.motive_identified = True
            self.resistance_score = max(0, self.resistance_score - 11)
            self.psychological_stress = min(100, self.psychological_stress + 10)
        elif preset_tag in ("PROVE_PURPOSE", "CONTRADICTION", "RECOVER_ASSET") or any(
            k in q_lower for k in ["mục đích", "nhận thức", "mâu thuẫn", "mật khẩu", "khắc phục", "chống nhà nước"]
        ):
            if len(self.presented_evidences) >= 2:
                self.purpose_proven = True
                self.resistance_score = max(0, self.resistance_score - 16)
            else:
                self.resistance_score = max(0, self.resistance_score - 8)
            self.psychological_stress = min(100, self.psychological_stress + 14)
        elif preset_tag in ("TRACE_NETWORK", "LENIENCY") or any(
            k in q_lower for k in ["đồng phạm", "đồng bọn", "ai chỉ đạo", "khoan hồng", "điều 51", "giảm nhẹ"]
        ):
            self.accomplice_traced = True
            drop = 15 if len(self.presented_evidences) >= 2 else 9
            self.resistance_score = max(0, self.resistance_score - drop)
            self.psychological_stress = min(100, self.psychological_stress + 9)
        else:
            self.resistance_score = max(0, self.resistance_score - 7)
            self.psychological_stress = min(100, self.psychological_stress + 7)

        self._update_meters()
        reply, tag = self._generate_natural_keyword_response(question, preset_tag, persona_idx, case_data)
        self._append_log(f"🗣 BỊ CAN AI ({case_data['suspect']}):\n  “{reply}”", tag)
        self._record_student_action(
            "Buồng hỏi cung AI",
            f"Đặt câu hỏi hỏi cung (#{self.interrogation_turns})",
            question,
            f"Ngoan cố còn {self.resistance_score}%"
        )
        self.evaluate_live_session()

    def _generate_natural_keyword_response(self, question: str, preset_tag: str, persona_idx: int, case_data: dict):
        """
        Bộ máy NLP Từ khóa & Động cơ đa chiều:
        Giúp bị can AI trả lời tự nhiên như người thật theo đúng nội dung câu hỏi của ĐTV
        (về tiền bạc, bị dụ dỗ, bị ép buộc, gia đình, thiết bị số, đồng phạm, mật khẩu, khoan hồng...).
        """
        q_lower = question.lower()
        suspect_short = case_data["suspect"].split("(")[0].strip()
        motive_idx = self.cmb_motive.current()

        # 1. Kiểm tra trước trong Ngân hàng Câu hỏi & Từ khóa tùy chỉnh của vụ án (custom_qa)
        for qa_item in case_data.get("custom_qa", []):
            kws = [k.lower().strip() for k in qa_item.get("keywords", []) if k.strip()]
            if question.strip() == qa_item.get("question", "").strip() or any(k in q_lower for k in kws):
                if self.resistance_score <= 30:
                    self.confession_achieved = True
                    self.purpose_proven = True
                    return qa_item.get("ans_low_res", ""), "suspect_confess"
                elif self.resistance_score <= 65:
                    return qa_item.get("ans_mid_res", ""), "suspect"
                else:
                    return qa_item.get("ans_high_res", ""), "suspect"

        # 2. Nhóm từ khóa về TIỀN BẠC / THÙ LAO / NỢ NẦN / TÀI KHOẢN / USDT
        if preset_tag == "MONEY_MOTIVE" or any(w in q_lower for w in ["tiền", "usdt", "bitcoin", "thù lao", "trả công", "nợ", "sao kê", "ngân hàng", "lương", "chi tiêu"]):
            if self.resistance_score > 65:
                return (
                    f"Thực lòng lúc đó kinh tế gia đình tôi rất túng quẫn, nợ nần chồng chất. Khi thấy họ hứa trả tiền công cao qua ví điện tử và tài khoản trung gian, "
                    f"tôi chỉ nghĩ làm thuê kiếm tiền trang trải chứ không nghĩ hành vi đó lại cấu thành '{self.current_crime}' nghiêm trọng thế này!",
                    "suspect"
                )
            elif self.resistance_score > 30:
                return (
                    f"Tôi thừa nhận vì lòng tham tiền bạc nên đã mờ mắt... Ban đầu họ chuyển cho tôi từng khoản nhỏ, tổng cộng đúng như sao kê mà Cơ quan điều tra đã thu giữ. "
                    f"Số tiền đó tôi đã tiêu xài và trả nợ một phần, phần còn lại đang nằm trong ví lạnh và tài khoản đứng tên người nhà.",
                    "suspect"
                )
            else:
                self.confession_achieved = True
                return (
                    f"Tôi xin khai nhận toàn bộ: Chính vì hám lợi số tiền thu lợi bất chính như trong chứng cứ EV03 và EV07 mà tôi đã bất chấp pháp luật thực hiện [{case_data['profile']}]. "
                    f"Tôi xin cung cấp toàn bộ tài khoản và tác động gia đình nộp lại 100% số tiền này để khắc phục hậu quả!",
                    "suspect_confess"
                )

        # 3. Nhóm từ khóa về BỊ DỤ DỖ / LÔI KÉO / LỪA GẠT / THAO TÚNG
        if preset_tag == "LURED_MOTIVE" or any(w in q_lower for w in ["dụ dỗ", "lôi kéo", "ai rủ", "lừa gạt", "hứa hẹn", "việc nhẹ", "nghe lời", "xúi giục"]):
            if self.resistance_score > 65:
                return (
                    f"Cán bộ ơi, ban đầu tôi hoàn toàn bị họ dẫn dắt và lừa gạt! Họ tiếp cận tôi qua mạng xã hội, nói đây chỉ là công việc hợp tác kỹ thuật / truyền thông bình thường, "
                    f"đến khi tôi làm xong bước đầu tiên thì họ mới lộ mặt thật và lôi tôi vào sâu hơn!",
                    "suspect"
                )
            elif self.resistance_score > 30:
                return (
                    f"Đúng là lúc đầu tôi bị họ dụ dỗ bằng những lời hứa hẹn đường mật và tiền bạc, nhưng sau vài lần làm việc thì tôi cũng nhận ra họ là tổ chức vi phạm pháp luật. "
                    f"Chỉ vì tiếc tiền công và sợ bị họ tố ngược nên tôi mới nhắm mắt làm tiếp...",
                    "suspect"
                )
            else:
                self.confession_achieved = True
                return (
                    f"Tôi xin thành khẩn khai rõ toàn bộ quá trình bị đối tượng cầm đầu dụ dỗ, lôi kéo từ tháng trước. Dù bị lôi kéo nhưng tôi nhận thức rõ sai phạm của mình trong vụ '{self.current_crime}', "
                    f"xin Điều tra viên ghi nhận để tôi lập công chuộc tội!",
                    "suspect_confess"
                )

        # 4. Nhóm từ khóa về BỊ CƯỠNG ÉP / ĐE DỌA / KHỐNG CHẾ
        if preset_tag == "COERCED_MOTIVE" or any(w in q_lower for w in ["ép buộc", "cưỡng ép", "đe dọa", "uy hiếp", "khống chế", "sợ", "bắt ép", "giữ hộ chiếu"]):
            if self.resistance_score > 60:
                return (
                    f"Sau lần đầu tiên tôi chót nhận tiền và gửi dữ liệu cho chúng, chúng đã lưu lại toàn bộ hình ảnh, giấy tờ cá nhân và địa chỉ nhà tôi để khống chế! "
                    f"Chúng dọa nếu tôi dừng lại hoặc báo Công an thì chúng sẽ tung hê tất cả và không để yên cho vợ con tôi...",
                    "suspect"
                )
            else:
                self.confession_achieved = True
                return (
                    f"Được Điều tra viên giải thích về cơ chế bảo vệ người khai báo, tôi đã trút bỏ được nỗi sợ hãi. Tôi xin giao nộp toàn bộ các tin nhắn chúng đe dọa, khống chế tôi "
                    f"và khai rõ toàn bộ chân rết của chúng!",
                    "suspect_confess"
                )

        # 5. Nhóm từ khóa về HOÀN CẢNH GIA ĐÌNH / VỢ CON / BỐ MẸ
        if preset_tag == "RAPPORT_FAMILY" or any(w in q_lower for w in ["gia đình", "vợ con", "bố mẹ", "con cái", "hoàn cảnh", "người thân", "vợ", "chồng"]):
            return (
                f"Nhắc đến gia đình tôi thực sự rất ân hận và xấu hổ... Bố mẹ tôi ở quê già yếu, vợ con tôi ở nhà hoàn toàn không hề biết tôi dính vào đường dây '{self.current_crime}' này. "
                f"Chỉ vì muốn có khoản tiền nhanh lo cho gia đình mà giờ tôi đẩy cả nhà vào cảnh tai tiếng thế này...",
                "suspect"
            )

        # 6. Nhóm từ khóa về MẬT KHẨU / KHÓA MÃ HÓA / THIẾT BỊ SỐ / RAM / TELEGRAM
        if preset_tag == "RECOVER_ASSET" or any(w in q_lower for w in ["mật khẩu", "password", "mã hóa", "khóa", "veracrypt", "ví lạnh", "seed", "mở khóa", "thu hồi"]):
            if self.resistance_score > 60:
                return (
                    f"Mật khẩu máy tính và phân vùng ẩn gồm nhiều ký tự phức tạp lắm, lúc bị bắt giữ tâm lý tôi hoảng loạn nên hiện tại chưa nhớ chính xác từng ký tự được...",
                    "suspect"
                )
            else:
                self.confession_achieved = True
                return (
                    f"Tôi xin tự nguyện cung cấp mật khẩu mở khóa phân vùng mã hóa là 'C500@Sec#2026' và cụm 12 từ khóa khôi phục ví lạnh để Cơ quan An ninh điều tra trích xuất toàn bộ dữ liệu và thu hồi tài sản!",
                    "suspect_confess"
                )

        # 7. Nhóm từ khóa về ĐỒNG PHẠM / ĐẦU MỐI CHỈ ĐẠO / MẠNG LƯỚI
        if preset_tag == "TRACE_NETWORK" or any(w in q_lower for w in ["đồng phạm", "đồng bọn", "ai chỉ đạo", "cầm đầu", "chủ mưu", "đường dây", "ngoài bị can"]):
            if self.resistance_score > 65:
                return (
                    f"Tôi chỉ liên lạc đơn tuyến qua ứng dụng nhắn tin mã hóa với một người xưng danh 'Sói Đêm', ngoài ra tôi không biết các mắt xích khác trong đường dây là ai.",
                    "suspect"
                )
            else:
                self.accomplice_traced = True
                return (
                    f"Tôi xin khai rõ các đồng phạm và đầu mối liên lạc: Người trực tiếp chỉ đạo tôi có tài khoản Telegram gắn với số điện thoại và ví USDT trong chứng cứ EV02, EV03; "
                    f"ngoài ra còn 02 đối tượng phụ trách giao nhận tại nội địa như trong biên bản đối chất EV08!",
                    "suspect_confess" if self.resistance_score <= 35 else "suspect"
                )

        # 8. Nhóm từ khóa về MÂU THUẪN LỜI KHAI / CHỨNG CỨ SỐ / KHOAN HỒNG
        if preset_tag == "CONTRADICTION" or any(w in q_lower for w in ["mâu thuẫn", "nói dối", "quanh co", "không khớp", "bts", "camera"]):
            return (
                f"Tôi... tôi xin lỗi Điều tra viên, đúng là lúc nãy vì quá sợ mức án nặng nên tôi đã khai không đúng về thời gian và địa điểm. "
                f"Trước dữ liệu định vị trạm BTS (EV05) và băng ghi hình (EV10), tôi xin khai lại trung thực chi tiết đó.",
                "suspect"
            )

        if preset_tag == "LENIENCY" or any(w in q_lower for w in ["khoan hồng", "giảm nhẹ", "điều 51", "ăn năn", "hối cải", "cơ hội"]):
            return (
                f"Nghe Điều tra viên giải thích rõ chính sách khoan hồng của pháp luật tại Điều 51 và khoản 3 chương An ninh quốc gia BLHS, tôi đã hiểu cơ hội duy nhất của mình lúc này là thành khẩn hợp tác. "
                f"Tôi xin khai báo toàn bộ sự thật để sớm được trở về với gia đình!",
                "suspect_confess" if self.resistance_score <= 45 else "suspect"
            )

        # 9. Phản hồi tổng quát kết hợp Động cơ phạm tội (MOTIVE_PROFILES) và 24 Mức Nhân cách
        if self.resistance_score <= 30:
            self.confession_achieved = True
            self.purpose_proven = True
            return (
                f"Trước hệ thống 10 vật chứng và dữ liệu điện tử có mã băm SHA-256 mà Điều tra viên đã công bố, tôi xin thành khẩn nhận tội về '{self.current_crime}'. "
                f"Xuất phát từ [{MOTIVE_PROFILES[motive_idx][0]}], tôi đã thực hiện hành vi [{case_data['profile']}]. Tôi xin ký nhận vào biên bản hỏi cung và nộp lại toàn bộ công cụ, tài sản phạm tội.",
                "suspect_confess"
            )

        if self.resistance_score <= 65:
            return (
                f"Tôi thừa nhận hành vi như tài liệu của Cơ quan điều tra đưa ra trong vụ '{self.current_crime}'... "
                f"Nhưng nguyên nhân sâu xa là do [{MOTIVE_PROFILES[motive_idx][0]}]. Mong Điều tra viên xem xét hoàn cảnh của tôi để tôi yên tâm khai rõ toàn bộ các tình tiết còn lại.",
                "suspect"
            )

        # Khi ngoan cố > 65%: Phản hồi theo Động cơ đang chọn kết hợp Nhân cách
        motive_high_res_replies = {
            0: f"Tôi khẳng định tôi làm việc đó chỉ thuần túy vì TIỀN BẠC để trang trải nợ nần chứ không hề có mục đích chính trị hay chống phá ai cả! Ai trả tiền cao thì tôi làm thôi!",
            1: f"Tôi thực sự là người BỊ DỤ DỖ, LỪA GẠT! Họ đăng tuyển dụng và nhờ vả trên mạng, tôi nhẹ dạ cả tin làm theo chứ đâu biết họ dùng kết quả đó vào việc phạm pháp!",
            2: f"Tôi bị bọn chúng ĐE DỌA và KHỐNG CHẾ! Chúng giữ giấy tờ và nắm điểm yếu của tôi, nếu tôi không làm theo thì chúng hại gia đình tôi, tôi hoàn toàn bị động!",
            3: f"Do tôi nhận thức pháp luật hạn chế, thấy mọi người trong hội nhóm làm và rủ rê thì tôi làm theo chứ không biết hành vi đó vi phạm '{self.current_crime}'!",
            4: f"Lúc đó do tôi bức xúc cá nhân chuyện công việc và đất đai nên mới nóng nảy làm vậy, chứ không phải hoạt động có tổ chức gì đâu!",
            5: f"Các thủ tục và khoản tiền đó là giao dịch dân sự và quà biếu tình cảm thông thường, không có chuyện lợi dụng chức vụ hay làm sai lệch hồ sơ!",
            6: f"Tôi giữ nguyên quan điểm của mình! Cơ quan điều tra muốn buộc tội tôi về '{self.current_crime}' thì phải đưa ra đủ chứng cứ gốc đã kiểm định SHA-256!"
        }
        return motive_high_res_replies.get(motive_idx, motive_high_res_replies[0]), "suspect"

    def unlock_all_evidences_demo(self):
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        ev_list = case_data.get("evidences", [])
        for ev_code, _ in ev_list:
            self.unlocked_evidences[ev_code] = True
        self._rebuild_evidence_buttons(ev_list)
        self._append_log(
            f"[HỆ THỐNG SECFORENSICS]: Đã mở khóa toàn bộ {len(ev_list)} Vật chứng / Chứng cứ (EV01 -> EV{len(ev_list):02d}) của vụ án [{self.current_crime}]. "
            f"Hãy dùng thanh cuộn bên trái để chọn và tung từng chứng cứ!",
            "system"
        )
        self._record_student_action("Buồng hỏi cung AI", "Mở khóa nhanh 10 vật chứng (Demo)", f"Mở khóa EV01 -> EV{len(ev_list):02d}", "Sẵn sàng công bố")
        self.evaluate_live_session()

    def present_evidence_to_ai(self, ev_code: str):
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        ev_list = case_data.get("evidences", [])
        ev_dict = dict(ev_list)
        ev_desc = ev_dict.get(ev_code, "")

        if not self.unlocked_evidences.get(ev_code, False):
            messagebox.showinfo(
                "Vật chứng đang khóa",
                f"Vật chứng [{ev_code}] chưa được trích xuất & giám định!\n\n"
                f"• Cách 1: Sang 'Phân hệ 2: Thao trường Điều tra số' để mở khóa theo quy trình.\n"
                f"• Cách 2: Bấm nút '⚡ Mở khóa nhanh toàn bộ 10 Vật chứng' ngay bên dưới danh sách cuộn."
            )
            return

        if ev_code in self.presented_evidences:
            messagebox.showinfo("Đã công bố", f"Vật chứng [{ev_code}] đã được công bố trước bị can rồi.")
            return

        self.presented_evidences.add(ev_code)
        self.interrogation_turns += 1
        self._rebuild_evidence_buttons(ev_list)

        drop = 15 if self.procedure_explained else 10
        self.resistance_score = max(0, self.resistance_score - drop)
        self.psychological_stress = min(100, self.psychological_stress + 14)
        if len(self.presented_evidences) >= 4:
            self.purpose_proven = True
        self._update_meters()

        now_str = datetime.now().strftime("%H:%M:%S")
        self._append_log(
            f"\n[{now_str}] 💥 ĐTV CÔNG BỐ VẬT CHỨNG / CHỨNG CỨ [{ev_code}] (Điều 107 & Điều 183 BLTTHS):\n"
            f"  “Công bố trước bị can chứng cứ đã niêm phong và kiểm định mã băm SHA-256: [{ev_desc}]. Bị can giải thích thế nào về chứng cứ này?”",
            "officer"
        )
        persona_idx = self.cmb_persona.current()
        reply, tag = self._generate_natural_keyword_response(ev_desc, "EVIDENCE_DROP", persona_idx, case_data)
        self._append_log(f"🗣 PHẢN ỨNG CỦA BỊ CAN AI TRƯỚC CHỨNG CỨ [{ev_code}]:\n  “{reply}”", tag)
        self._record_student_action(
            "Buồng hỏi cung AI",
            f"Công bố vật chứng [{ev_code}]",
            ev_desc,
            f"Ngoan cố giảm còn {self.resistance_score}%"
        )
        self.evaluate_live_session()

    # ==========================================================================
    # PHÂN HỆ 2: THAO TRƯỜNG ĐIỀU TRA SỐ (MỞ KHÓA 10 VẬT CHỨNG EV01 -> EV10)
    # ==========================================================================
    def _init_tab_forensics(self):
        pane = tk.Frame(self.tab_forensics, bg="#F1F5F9")
        pane.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        top_bar = tk.LabelFrame(
            pane,
            text=" QUY TRÌNH THU THẬP, GIÁM ĐỊNH & MỞ KHÓA 10 VẬT CHỨNG ĐẶC THÙ CỦA VỤ ÁN (EV01 -> EV10) ",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#091E3A",
            padx=10,
            pady=8
        )
        top_bar.pack(fill=tk.X, pady=(0, 8))

        self.lbl_forensic_target = tk.Label(top_bar, text="", font=("Segoe UI", 9, "bold"), fg="#1E3A8A", bg="#FFFFFF")
        self.lbl_forensic_target.pack(anchor=tk.W, pady=(0, 6))

        btn_row = tk.Frame(top_bar, bg="#FFFFFF")
        btn_row.pack(fill=tk.X)
        ttk.Button(btn_row, text="🔌 Bước 1: Thu giữ Hiện trường & Trích xuất nóng RAM (Mở EV01 - EV03)", style="Primary.TButton", command=lambda: self.run_forensic_batch(["EV01", "EV02", "EV03"], "Bước 1: Live Forensics & Khám nghiệm hiện trường")).pack(side=tk.LEFT, padx=3)
        ttk.Button(btn_row, text="🔍 Bước 2: Khôi phục Dữ liệu xóa & Định vị BTS (Mở EV04 - EV06)", style="Primary.TButton", command=lambda: self.run_forensic_batch(["EV04", "EV05", "EV06"], "Bước 2: Deep Carving & Phân tích trạm BTS")).pack(side=tk.LEFT, padx=3)
        ttk.Button(btn_row, text="⛓ Bước 3: Truy vết Dòng tiền, Giám định KTHS & Trinh sát (Mở EV07 - EV10)", style="Success.TButton", command=lambda: self.run_forensic_batch(["EV07", "EV08", "EV09", "EV10"], "Bước 3: Truy vết On-chain & Giám định tư pháp")).pack(side=tk.LEFT, padx=3)

        console_box = tk.LabelFrame(pane, text=" MÀN HÌNH TERMINAL ĐIỀU TRA SỐ & KIỂM ĐỊNH MÃ BĂM SHA-256 (10 VẬT CHỨNG) ", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#091E3A", padx=8, pady=6)
        console_box.pack(fill=tk.BOTH, expand=True)

        self.txt_forensic_console = scrolledtext.ScrolledText(console_box, wrap=tk.WORD, font=("Consolas", 10), bg="#020617", fg="#38BDF8", padx=12, pady=10)
        self.txt_forensic_console.pack(fill=tk.BOTH, expand=True)
        self._refresh_forensic_tab()

    def _refresh_forensic_tab(self):
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        self.lbl_forensic_target.config(text=f"🎯 Chuyên án đang phân tích: [{self.current_crime}] — Bị can: {case_data['suspect']}")
        self.txt_forensic_console.delete("1.0", tk.END)
        self.txt_forensic_console.insert(
            tk.END,
            f"====================================================================================================\n"
            f"C500-SECFORENSICS WORKSTATION v6.0 — TRẠM THU THẬP & GIÁM ĐỊNH 10 VẬT CHỨNG KHỐI AN NINH ĐIỀU TRA\n"
            f"Chuyên án : {self.current_crime}\n"
            f"Bị can    : {case_data['suspect']}\n"
            f"Hướng dẫn : Thực hiện Bước 1 -> Bước 2 -> Bước 3 để mở khóa đầy đủ 10 vật chứng (EV01 -> EV10).\n"
            f"====================================================================================================\n\n"
        )

    def run_forensic_batch(self, ev_codes: list, step_title: str):
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        ev_list = case_data.get("evidences", [])
        ev_dict = dict(ev_list)

        self.txt_forensic_console.insert(tk.END, f"=== THỰC THI {step_title.upper()} ===\n")
        unlocked_now = []
        for code in ev_codes:
            if code in ev_dict:
                desc = ev_dict[code]
                h = hashlib.sha256(f"{self.current_crime}_{code}_{desc}".encode("utf-8")).hexdigest()
                self.unlocked_evidences[code] = True
                unlocked_now.append(code)
                self.txt_forensic_console.insert(
                    tk.END,
                    f"  [+] Đã thu thập & niêm phong [{code}]: {desc}\n"
                    f"      -> Mã băm SHA-256: {h}\n"
                )
        self.txt_forensic_console.insert(tk.END, f"[✔] ĐÃ MỞ KHÓA THÀNH CÔNG: {', '.join(unlocked_now)} TẠI KHO VẬT CHỨNG BUỒNG HỎI CUNG!\n----------------------------------------------------------------------------------------------------\n")
        self.txt_forensic_console.see(tk.END)

        self._rebuild_evidence_buttons(ev_list)
        self._record_student_action("Thao trường Điều tra số", step_title, f"Mở khóa {', '.join(unlocked_now)}", "Đạt chuẩn Đ.107 BLTTHS")
        self.evaluate_live_session()

    # ==========================================================================
    # PHÂN HỆ 3: CÔNG CỤ THÊM / SỬA VÍ DỤ, KHO VẬT CHỨNG & CÂU HỎI ĐTV - BỊ CAN
    # ==========================================================================
    def _init_tab_editor(self):
        pane = tk.Frame(self.tab_editor, bg="#F1F5F9")
        pane.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        left_ed = tk.LabelFrame(
            pane,
            text=" A. THÊM MỚI HOẶC CHỈNH SỬA VÍ DỤ TỘI DANH & KHO 10 VẬT CHỨNG ",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#091E3A",
            padx=10,
            pady=8
        )
        left_ed.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 6))

        tk.Label(left_ed, text="1. Chọn Nhóm tội phạm:", bg="#FFFFFF", font=("Segoe UI", 8, "bold")).pack(anchor=tk.W)
        self.ed_cmb_group = ttk.Combobox(left_ed, font=("Segoe UI", 9), values=list(SECURITY_CRIMES_DB.keys()))
        self.ed_cmb_group.current(0)
        self.ed_cmb_group.pack(fill=tk.X, pady=2)

        tk.Label(left_ed, text="2. Tên Tội danh / Ví dụ thực hành (Có thể gõ tên mới để thêm):", bg="#FFFFFF", font=("Segoe UI", 8, "bold")).pack(anchor=tk.W)
        self.ed_ent_crime = tk.Entry(left_ed, font=("Segoe UI", 9, "bold"), bg="#F8FAFC")
        self.ed_ent_crime.pack(fill=tk.X, pady=2)

        tk.Label(left_ed, text="3. Họ tên & Lý lịch Bị can giả lập:", bg="#FFFFFF", font=("Segoe UI", 8, "bold")).pack(anchor=tk.W)
        self.ed_ent_suspect = tk.Entry(left_ed, font=("Segoe UI", 9), bg="#F8FAFC")
        self.ed_ent_suspect.pack(fill=tk.X, pady=2)

        tk.Label(left_ed, text="4. Tóm tắt tình huống & Động cơ phạm tội (Tiền bạc, Bị dụ dỗ, Chức vụ...):", bg="#FFFFFF", font=("Segoe UI", 8, "bold")).pack(anchor=tk.W)
        self.ed_txt_profile = tk.Text(left_ed, height=3, font=("Segoe UI", 9), bg="#F8FAFC", wrap=tk.WORD)
        self.ed_txt_profile.pack(fill=tk.X, pady=2)

        tk.Label(left_ed, text="5. Yếu tố cấu thành cốt lõi cần chứng minh:", bg="#FFFFFF", font=("Segoe UI", 8, "bold")).pack(anchor=tk.W)
        self.ed_txt_prove = tk.Text(left_ed, height=2, font=("Segoe UI", 9), bg="#F8FAFC", wrap=tk.WORD)
        self.ed_txt_prove.pack(fill=tk.X, pady=2)

        tk.Label(left_ed, text="6. Danh sách Vật chứng / Chứng cứ (Mỗi dòng theo mẫu: EV01 | Nội dung vật chứng):", bg="#FFFFFF", font=("Segoe UI", 8, "bold")).pack(anchor=tk.W)
        self.ed_txt_evidences = scrolledtext.ScrolledText(left_ed, height=10, font=("Consolas", 9), bg="#F8FAFC", wrap=tk.WORD)
        self.ed_txt_evidences.pack(fill=tk.BOTH, expand=True, pady=2)

        ed_btn_row = tk.Frame(left_ed, bg="#FFFFFF")
        ed_btn_row.pack(fill=tk.X, pady=4)
        ttk.Button(ed_btn_row, text="📥 Nạp dữ liệu từ Tội danh đang chọn", command=self.load_current_case_into_editor).pack(side=tk.LEFT, padx=3)
        ttk.Button(ed_btn_row, text="💾 Lưu / Cập nhật Ví dụ & Vật chứng này", style="Success.TButton", command=self.save_case_from_editor).pack(side=tk.LEFT, padx=3)

        # Cột phải của trình soạn thảo: Thêm / Sửa Câu hỏi ĐTV & Câu trả lời Bị can theo từ khóa
        right_ed = tk.LabelFrame(
            pane,
            text=" B. THÊM / SỬA CÂU HỎI ĐIỀU TRA VIÊN & CÂU TRẢ LỜI BỊ CAN THEO TỪ KHÓA ",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#091E3A",
            padx=10,
            pady=8
        )
        right_ed.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(6, 0))

        tk.Label(right_ed, text="1. Câu hỏi của Điều tra viên (Hiển thị trong danh sách gợi ý):", bg="#FFFFFF", font=("Segoe UI", 8, "bold")).pack(anchor=tk.W)
        self.ed_ent_q = tk.Entry(right_ed, font=("Segoe UI", 9), bg="#F8FAFC")
        self.ed_ent_q.pack(fill=tk.X, pady=2)

        tk.Label(right_ed, text="2. Các từ khóa nhận diện câu hỏi (Cách nhau bằng dấu phẩy, ví dụ: tiền bạc, bao nhiêu tiền, ai rủ):", bg="#FFFFFF", font=("Segoe UI", 8, "bold")).pack(anchor=tk.W)
        self.ed_ent_kw = tk.Entry(right_ed, font=("Segoe UI", 9), bg="#F8FAFC")
        self.ed_ent_kw.pack(fill=tk.X, pady=2)

        tk.Label(right_ed, text="3. Câu trả lời của Bị can khi ĐANG NGOAN CỐ (>65%):", bg="#FFFFFF", font=("Segoe UI", 8, "bold"), fg="#DC2626").pack(anchor=tk.W)
        self.ed_txt_ans_high = tk.Text(right_ed, height=3, font=("Segoe UI", 9), bg="#FEF2F2", wrap=tk.WORD)
        self.ed_txt_ans_high.pack(fill=tk.X, pady=2)

        tk.Label(right_ed, text="4. Câu trả lời của Bị can khi BẮT ĐẦU DAO ĐỘNG (31% - 65%):", bg="#FFFFFF", font=("Segoe UI", 8, "bold"), fg="#D97706").pack(anchor=tk.W)
        self.ed_txt_ans_mid = tk.Text(right_ed, height=3, font=("Segoe UI", 9), bg="#FFFBEB", wrap=tk.WORD)
        self.ed_txt_ans_mid.pack(fill=tk.X, pady=2)

        tk.Label(right_ed, text="5. Câu trả lời của Bị can khi THÀNH KHẨN NHẬN TỘI (<=30%):", bg="#FFFFFF", font=("Segoe UI", 8, "bold"), fg="#059669").pack(anchor=tk.W)
        self.ed_txt_ans_low = tk.Text(right_ed, height=3, font=("Segoe UI", 9), bg="#ECFDF5", wrap=tk.WORD)
        self.ed_txt_ans_low.pack(fill=tk.X, pady=2)

        qa_btn_row = tk.Frame(right_ed, bg="#FFFFFF")
        qa_btn_row.pack(fill=tk.X, pady=4)
        ttk.Button(qa_btn_row, text="➕ Thêm Kịch bản Hỏi - Đáp này vào Vụ án hiện tại", style="Primary.TButton", command=self.add_qa_to_current_case).pack(side=tk.LEFT, padx=3)

        tk.Label(right_ed, text="Danh sách các kịch bản Hỏi - Đáp đã cài đặt cho vụ án hiện tại:", bg="#FFFFFF", font=("Segoe UI", 8, "bold")).pack(anchor=tk.W, pady=(4, 1))
        self.ed_txt_qa_list = scrolledtext.ScrolledText(right_ed, height=8, font=("Consolas", 8), bg="#0F172A", fg="#38BDF8", wrap=tk.WORD)
        self.ed_txt_qa_list.pack(fill=tk.BOTH, expand=True)

        self.load_current_case_into_editor()

    def load_current_case_into_editor(self):
        cdata = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        self.ed_cmb_group.set(self.current_group)
        self.ed_ent_crime.delete(0, tk.END)
        self.ed_ent_crime.insert(0, self.current_crime)
        self.ed_ent_suspect.delete(0, tk.END)
        self.ed_ent_suspect.insert(0, cdata["suspect"])

        self.ed_txt_profile.delete("1.0", tk.END)
        self.ed_txt_profile.insert(tk.END, cdata["profile"])

        self.ed_txt_prove.delete("1.0", tk.END)
        self.ed_txt_prove.insert(tk.END, cdata["must_prove"])

        self.ed_txt_evidences.delete("1.0", tk.END)
        for code, desc in cdata.get("evidences", []):
            self.ed_txt_evidences.insert(tk.END, f"{code} | {desc}\n")

        self._refresh_editor_qa_preview()

    def _refresh_editor_qa_preview(self):
        cdata = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        self.ed_txt_qa_list.delete("1.0", tk.END)
        for i, qa in enumerate(cdata.get("custom_qa", []), start=1):
            self.ed_txt_qa_list.insert(
                tk.END,
                f"[{i}] HỎI: {qa['question']}\n"
                f"    • Từ khóa: {', '.join(qa.get('keywords', []))}\n"
                f"    • Trả lời (Ngoan cố): {qa.get('ans_high_res', '')}\n"
                f"    • Trả lời (Thành khẩn): {qa.get('ans_low_res', '')}\n"
                f"--------------------------------------------------------------------------------\n"
            )

    def save_case_from_editor(self):
        grp = self.ed_cmb_group.get().strip() or self.current_group
        crime_name = self.ed_ent_crime.get().strip()
        suspect = self.ed_ent_suspect.get().strip()
        profile = self.ed_txt_profile.get("1.0", tk.END).strip()
        prove = self.ed_txt_prove.get("1.0", tk.END).strip()
        raw_evs = self.ed_txt_evidences.get("1.0", tk.END).strip().splitlines()

        if not crime_name or not suspect:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng nhập đầy đủ Tên tội danh và Họ tên bị can!")
            return

        parsed_evs = []
        for idx, line in enumerate(raw_evs, start=1):
            if "|" in line:
                parts = line.split("|", 1)
                parsed_evs.append((parts[0].strip(), parts[1].strip()))
            elif line.strip():
                parsed_evs.append((f"EV{idx:02d}", line.strip()))

        if grp not in SECURITY_CRIMES_DB:
            SECURITY_CRIMES_DB[grp] = {}

        existing_qa = SECURITY_CRIMES_DB[grp].get(crime_name, {}).get("custom_qa", [])
        SECURITY_CRIMES_DB[grp][crime_name] = {
            "suspect": suspect,
            "profile": profile,
            "must_prove": prove,
            "evidences": parsed_evs,
            "custom_qa": existing_qa
        }
        self._persist_custom_db()

        self.cmb_group.config(values=list(SECURITY_CRIMES_DB.keys()))
        self.cmb_group.set(grp)
        self.current_group = grp
        self.cmb_crime.config(values=list(SECURITY_CRIMES_DB[grp].keys()))
        self.cmb_crime.set(crime_name)
        self.current_crime = crime_name
        self._load_selected_case_data(reset_log=True)
        self._record_student_action("Trình soạn thảo", "Lưu/Cập nhật ví dụ thực hành", crime_name, f"{len(parsed_evs)} vật chứng")
        messagebox.showinfo("Lưu thành công", f"Đã cập nhật tình huống [{crime_name}] với {len(parsed_evs)} vật chứng vào hệ thống!")

    def add_qa_to_current_case(self):
        q = self.ed_ent_q.get().strip()
        kw_raw = self.ed_ent_kw.get().strip()
        ans_h = self.ed_txt_ans_high.get("1.0", tk.END).strip()
        ans_m = self.ed_txt_ans_mid.get("1.0", tk.END).strip()
        ans_l = self.ed_txt_ans_low.get("1.0", tk.END).strip()

        if not q or not ans_l:
            messagebox.showwarning("Thiếu dữ liệu", "Vui lòng nhập Câu hỏi của ĐTV và Câu trả lời của bị can!")
            return

        kws = [k.strip() for k in kw_raw.split(",") if k.strip()]
        cdata = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        if "custom_qa" not in cdata:
            cdata["custom_qa"] = []

        cdata["custom_qa"].append({
            "question": q,
            "keywords": kws,
            "ans_high_res": ans_h or "Tôi chưa thể trả lời câu hỏi này nếu chưa có chứng cứ.",
            "ans_mid_res": ans_m or ans_l,
            "ans_low_res": ans_l
        })
        self._persist_custom_db()
        self._refresh_editor_qa_preview()
        self._load_selected_case_data(reset_log=False)

        self.ed_ent_q.delete(0, tk.END)
        self.ed_ent_kw.delete(0, tk.END)
        self.ed_txt_ans_high.delete("1.0", tk.END)
        self.ed_txt_ans_mid.delete("1.0", tk.END)
        self.ed_txt_ans_low.delete("1.0", tk.END)
        self._record_student_action("Trình soạn thảo", "Bổ sung câu hỏi ĐTV & trả lời bị can", q, f"Từ khóa: {kw_raw}")
        messagebox.showinfo("Đã thêm", "Đã thêm kịch bản Câu hỏi ĐTV - Câu trả lời Bị can vào vụ án hiện tại!")

    def _persist_custom_db(self):
        try:
            with open(CUSTOM_DATA_FILE, "w", encoding="utf-8") as f:
                json.dump(SECURITY_CRIMES_DB, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    # ==========================================================================
    # PHÂN HỆ 4: ĐỐI CHIẾU ĐỊNH TỘI DANH & PHÂN ĐỊNH THẨM QUYỀN
    # ==========================================================================
    def _init_tab_compare(self):
        pane = tk.Frame(self.tab_compare, bg="#F1F5F9")
        pane.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        box = tk.LabelFrame(
            pane,
            text=" CẨM NANG ĐỐI CHIẾU CẤU THÀNH TỘI PHẠM & PHÂN ĐỊNH THẨM QUYỀN ĐIỀU TRA (KHỐI AN NINH vs KHỐI CẢNH SÁT) ",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#091E3A",
            padx=10,
            pady=8
        )
        box.pack(fill=tk.BOTH, expand=True)

        self.txt_compare_view = scrolledtext.ScrolledText(box, wrap=tk.WORD, font=("Segoe UI", 10), bg="#FFFFFF", fg="#0F172A", padx=12, pady=10)
        self.txt_compare_view.pack(fill=tk.BOTH, expand=True)
        self._refresh_compare_tab()

    def _refresh_compare_tab(self):
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        article_code = self.current_crime.split(" - ")[0].strip()
        specific_note = LEGAL_COMPARISON_DB.get(
            article_code,
            "• Phân định thẩm quyền: Thuộc thẩm quyền điều tra của Cơ quan An ninh điều tra theo Điều 163 BLTTHS và Luật Tổ chức cơ quan điều tra hình sự."
        )

        content = (
            f"========================================================================================================\n"
            f"   PHÂN TÍCH ĐỊNH TỘI DANH & ĐỘNG CƠ PHẠM TỘI ĐỐI VỚI VỤ ÁN: [{self.current_crime.upper()}]\n"
            f"========================================================================================================\n"
            f"1. Đối tượng bị khởi tố : {case_data['suspect']}\n"
            f"2. Yêu cầu chứng minh   : {case_data['must_prove']}\n"
            f"3. Lưu ý phân biệt tội danh & động cơ (Tiền bạc / Bị dụ dỗ vs Chống chính quyền nhân dân):\n"
            f"   -> {specific_note}\n\n"
            f"--------------------------------------------------------------------------------------------------------\n"
            f"BẢNG ĐỐI CHIẾU CÁC CẶP TỘI DANH TRỌNG TÂM TRONG THỰC TIỄN ĐIỀU TRA:\n"
            f"--------------------------------------------------------------------------------------------------------\n"
        )
        for k, v in LEGAL_COMPARISON_DB.items():
            content += f"  ▪ [{k}]: {v}\n\n"

        self.txt_compare_view.delete("1.0", tk.END)
        self.txt_compare_view.insert(tk.END, content)

    # ==========================================================================
    # PHÂN HỆ 5: SỐ HÓA & ẨN DANH HÓA HỒ SƠ MẬT (SecDeID)
    # ==========================================================================
    def _init_tab_deid(self):
        pane = tk.Frame(self.tab_deid, bg="#F1F5F9")
        pane.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        ctrl = tk.Frame(pane, bg="#F1F5F9")
        ctrl.pack(fill=tk.X, pady=(0, 6))
        ttk.Button(ctrl, text="📄 Nạp Hồ sơ gốc của Tội danh đang chọn", command=self._load_sample_raw_dossier).pack(side=tk.LEFT, padx=4)
        ttk.Button(ctrl, text="🔐 Thực thi Ẩn danh hóa (SecDeID) & Đóng dấu SHA-256", style="Primary.TButton", command=self.run_deidentification).pack(side=tk.LEFT, padx=4)

        split = tk.Frame(pane, bg="#F1F5F9")
        split.pack(fill=tk.BOTH, expand=True)

        left_box = tk.LabelFrame(split, text=" HỒ SƠ NGHIỆP VỤ GỐC (CHỨA PII, CCCD, SĐT, VÍ CRYPTO, MẬT DANH TRINH SÁT) ", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#991B1B", padx=6, pady=6)
        left_box.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))
        self.txt_deid_in = scrolledtext.ScrolledText(left_box, wrap=tk.WORD, font=("Segoe UI", 10), padx=8, pady=8)
        self.txt_deid_in.pack(fill=tk.BOTH, expand=True)

        right_box = tk.LabelFrame(split, text=" HỒ SƠ ĐÃ ẨN DANH HÓA (ĐỦ ĐIỀU KIỆN ĐƯA VÀO KHO HỌC LIỆU SỐ C500 - NĐ 125/2026/NĐ-CP) ", font=("Segoe UI", 9, "bold"), bg="#FFFFFF", fg="#065F46", padx=6, pady=6)
        right_box.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(5, 0))
        self.txt_deid_out = scrolledtext.ScrolledText(right_box, wrap=tk.WORD, font=("Segoe UI", 10), bg="#F8FAFC", padx=8, pady=8)
        self.txt_deid_out.pack(fill=tk.BOTH, expand=True)

        self._load_sample_raw_dossier()

    def _load_sample_raw_dossier(self):
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        raw_text = (
            f"BÁO CÁO KẾT QUẢ ĐIỀU TRA VỤ ÁN: {self.current_crime.upper()}\n"
            f"-----------------------------------------------------------------------------\n"
            f"1. Lý lịch bị can: {case_data['suspect']}.\n"
            f"   - Số CCCD: 038088019482 | Điện thoại liên lạc: 0912345678 / 0987654321.\n"
            f"   - Nơi cư trú: Số 48 Nguyễn Trãi, phường Thanh Xuân Trung, Hà Nội.\n"
            f"   - Tài khoản ngân hàng: 19036899123456 | Ví USDT (TRC-20): TLa2f6VPqDgRE67v1736s7bJ8Ray5wYjU7.\n"
            f"2. Nguồn phát hiện: Trinh sát viên TS-A09-882 và cơ sở bí mật CSBM-QN04 báo cáo.\n"
            f"3. Tóm tắt hành vi phạm tội:\n   {case_data['profile']}\n"
            f"4. Chứng cứ trọng tâm:\n   - {case_data['evidences'][0][1]}\n   - {case_data['evidences'][2][1]}\n"
            f"5. Yêu cầu chứng minh: {case_data['must_prove']}\n"
        )
        self.txt_deid_in.delete("1.0", tk.END)
        self.txt_deid_in.insert(tk.END, raw_text)
        self.txt_deid_out.delete("1.0", tk.END)

    def run_deidentification(self):
        raw = self.txt_deid_in.get("1.0", tk.END).strip()
        if not raw:
            return
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        suspect_name = case_data["suspect"].split("(")[0].strip()

        masked = raw.replace(suspect_name, "[BỊ_CAN_MÃ_HÓA_BC01]")
        masked = re.sub(r"\b\d{12}\b", "[CCCD_ĐÃ_MÃ_HÓA]", masked)
        masked = re.sub(r"\b0\d{9}\b", "[SĐT_ĐÃ_ẨN]", masked)
        masked = re.sub(r"\b\d{13,16}\b", "[STK_NGÂN_HÀNG_ĐÃ_ẨN]", masked)
        masked = re.sub(r"\bT[A-Za-z0-9]{33}\b", "[VÍ_CRYPTO_TRC20_ĐÃ_ẨN]", masked)
        masked = re.sub(r"\b(TS-[A-Z0-9-]+|CSBM-[A-Z0-9-]+)\b", "[MẬT_DANH_NGHIỆP_VỤ_TUYỆT_MẬT]", masked)
        masked = re.sub(r"Số \d+ [^\n]+", "[ĐỊA_CHỈ_CƯ_TRÚ_ĐÃ_ẨN_DANH]", masked)

        doc_hash = hashlib.sha256(masked.encode("utf-8")).hexdigest()
        self.txt_deid_out.delete("1.0", tk.END)
        self.txt_deid_out.insert(
            tk.END,
            f"{masked}\n\n"
            f"=============================================================================\n"
            f"[CHỨNG THỰC SECDEID v6.0 — TUÂN THỦ LUẬT BẢO VỆ BMNN & NĐ 125/2026/NĐ-CP]\n"
            f"• Mã băm SHA-256 Hồ sơ Học liệu sạch: {doc_hash}\n"
            f"============================================================================="
        )
        self._record_student_action("Ẩn danh hóa SecDeID", "Mã hóa dữ liệu định danh PII & Mật danh", self.current_crime, f"SHA-256: {doc_hash[:12]}...")

    # ==========================================================================
    # PHÂN HỆ 6: CHẤM ĐIỂM HỌC VIÊN & XUẤT WORD (.DOC) / EXCEL (.CSV/.XLS) TRÌNH TỰ THỰC HÀNH
    # ==========================================================================
    def _init_tab_audit(self):
        pane = tk.Frame(self.tab_audit, bg="#F1F5F9")
        pane.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        top_ctrl = tk.Frame(pane, bg="#F1F5F9")
        top_ctrl.pack(fill=tk.X, pady=(0, 6))

        ttk.Button(top_ctrl, text="📊 Cập nhật Bảng điểm & Trình tự thực hành", style="Primary.TButton", command=self.evaluate_live_session).pack(side=tk.LEFT, padx=3)
        ttk.Button(top_ctrl, text="📘 LƯU KẾT QUẢ RA FILE WORD (.DOC)", style="Success.TButton", command=self.export_to_word_doc).pack(side=tk.LEFT, padx=3)
        ttk.Button(top_ctrl, text="📗 LƯU KẾT QUẢ RA FILE EXCEL (.CSV / .XLS)", style="Success.TButton", command=self.export_to_excel_csv).pack(side=tk.LEFT, padx=3)
        ttk.Button(top_ctrl, text="📝 Kết xuất Biên bản Hỏi cung chuẩn TTHS", command=self.generate_formal_interrogation_minutes).pack(side=tk.LEFT, padx=3)

        audit_box = tk.LabelFrame(
            pane,
            text=" PHIẾU ĐÁNH GIÁ KẾT QUẢ THỰC HÀNH CỦA HỌC VIÊN & NHẬT KÝ TRÌNH TỰ THAO TÁC (THANG ĐIỂM 100) ",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#091E3A",
            padx=8,
            pady=6
        )
        audit_box.pack(fill=tk.BOTH, expand=True)

        self.txt_final_audit = scrolledtext.ScrolledText(audit_box, wrap=tk.WORD, font=("Consolas", 10), bg="#FFFFFF", fg="#0F172A", padx=12, pady=10)
        self.txt_final_audit.pack(fill=tk.BOTH, expand=True)
        self.evaluate_live_session()

    def _compute_scores(self):
        score_proc = 20 if (self.procedure_explained and self.recording_announced) else 0
        unlocked_cnt = sum(1 for v in self.unlocked_evidences.values() if v)
        score_forensic = min(20, unlocked_cnt * 2)  # 10 vật chứng * 2đ = 20đ
        score_ev_use = min(25, len(self.presented_evidences) * 5)  # Tung >= 5 vật chứng đạt tối đa 25đ
        score_purpose = 20 if (self.purpose_proven or self.motive_identified) else (10 if self.resistance_score <= 55 else 0)
        score_psych = 15 if (self.confession_achieved or self.resistance_score <= 30) else (8 if self.resistance_score <= 60 else 2)
        penalty = self.leading_question_violations * 10

        total = max(0, min(100, score_proc + score_forensic + score_ev_use + score_purpose + score_psych - penalty))
        rank = (
            "XUẤT SẮC (Đạt chuẩn Điều tra viên An ninh Chuyên sâu)" if total >= 85
            else "KHÁ - TỐT (Đảm bảo yêu cầu tố tụng và chiến thuật)" if total >= 70
            else "ĐẠT YÊU CẦU (Cần củng cố chiến thuật tung vật chứng)" if total >= 50
            else "CHƯA ĐẠT (Cần hoàn thiện thủ tục tố tụng & trích xuất vật chứng)"
        )
        return {
            "score_proc": score_proc,
            "unlocked_cnt": unlocked_cnt,
            "score_forensic": score_forensic,
            "score_ev_use": score_ev_use,
            "score_purpose": score_purpose,
            "score_psych": score_psych,
            "penalty": penalty,
            "total": total,
            "rank": rank
        }

    def evaluate_live_session(self):
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        sc = self._compute_scores()
        st = self.student_info

        action_lines = ""
        for act in self.student_action_log:
            action_lines += f"  [{act['step']:02d}] {act['time']} | {act['module']:<24} | {act['action']:<38} | {act['result']}\n"

        report = (
            f"========================================================================================================\n"
            f"       HỌC VIỆN AN NINH NHÂN DÂN - KHOA AN NINH ĐIỀU TRA (C500)\n"
            f"       PHIẾU ĐÁNH GIÁ KẾT QUẢ THỰC HÀNH & TRÌNH TỰ TÁC NGHIỆP CỦA HỌC VIÊN (SECAUDIT v6.0)\n"
            f"========================================================================================================\n"
            f"I. THÔNG TIN HỌC VIÊN THỰC HÀNH:\n"
            f"  • Họ và tên học viên : {st['full_name']}\n"
            f"  • Ngày tháng năm sinh: {st['dob']}\n"
            f"  • Lớp / Đơn vị       : {st['class_name']}\n"
            f"  • Số báo danh (SBD)  : {st['student_id']}\n"
            f"  • Thời điểm bắt đầu  : {st['login_time']} | Thời điểm chấm: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n"
            f"--------------------------------------------------------------------------------------------------------\n"
            f"II. THÔNG TIN VỤ ÁN & KỊCH BẢN ĐẤU TRANH HỎI CUNG:\n"
            f"  • Tội danh thụ lý    : {self.current_crime}\n"
            f"  • Bị can mô phỏng    : {case_data['suspect']}\n"
            f"  • Động cơ phạm tội   : {self.cmb_motive.get()}\n"
            f"  • Ma trận Nhân cách  : {self.cmb_persona.get()}\n"
            f"--------------------------------------------------------------------------------------------------------\n"
            f"III. BẢNG CHẤM ĐIỂM CHI TIẾT (THANG ĐIỂM 100):\n"
            f"  1. Tuân thủ Thủ tục Tố tụng (Điều 60 & Điều 183 BLTTHS - Ghi âm, ghi hình) : {sc['score_proc']:02d} / 20 điểm\n"
            f"  2. Mở khóa & Kiểm định Kho 10 Vật chứng SHA-256 (Điều 107 BLTTHS)          : {sc['score_forensic']:02d} / 20 điểm ({sc['unlocked_cnt']}/10 vật chứng)\n"
            f"  3. Nghệ thuật Công bố Vật chứng đúng thời điểm bẻ gãy ngụy biện            : {sc['score_ev_use']:02d} / 25 điểm ({len(self.presented_evidences)}/10 đã tung)\n"
            f"  4. Đấu tranh làm rõ Động cơ (Tiền bạc/Dụ dỗ...) & Mục đích phạm tội        : {sc['score_purpose']:02d} / 20 điểm\n"
            f"  5. Khuất phục Ma trận Tâm lý Bị can AI (Độ ngoan cố còn {self.resistance_score:02d}%)              : {sc['score_psych']:02d} / 15 điểm\n"
            f"  6. Điểm trừ vi phạm Tố tụng (Mớm cung / Gợi cung: {self.leading_question_violations} lần)                   : -{sc['penalty']:02d} điểm\n"
            f"--------------------------------------------------------------------------------------------------------\n"
            f"==> TỔNG ĐIỂM ĐẠT ĐƯỢC: {sc['total']} / 100 ĐIỂM | XẾP LOẠI: {sc['rank']}\n"
            f"========================================================================================================\n\n"
            f"IV. TRÌNH TỰ CÁC BƯỚC HỌC VIÊN ĐÃ THỰC HIỆN TRONG QUÁ TRÌNH DÙNG PHẦN MỀM:\n"
            f"--------------------------------------------------------------------------------------------------------\n"
            f"  STT  Thời gian | Phân hệ tác nghiệp       | Hành động thực hiện                    | Kết quả / Ghi chú\n"
            f"--------------------------------------------------------------------------------------------------------\n"
            f"{action_lines if action_lines else '  (Chưa ghi nhận thao tác)\n'}"
            f"========================================================================================================\n"
        )
        self.txt_final_audit.delete("1.0", tk.END)
        self.txt_final_audit.insert(tk.END, report)

    def generate_formal_interrogation_minutes(self):
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        st = self.student_info
        now = datetime.now()
        audio_hash = hashlib.sha256(self.txt_interrogation_log.get("1.0", tk.END).encode("utf-8")).hexdigest()
        minutes = (
            f"\n========================================================================================================\n"
            f"                           CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\n"
            f"                               Độc lập - Tự do - Hạnh phúc\n"
            f"                                BIÊN BẢN HỎI CUNG BỊ CAN\n"
            f"                (Thực hiện ghi âm, ghi hình có âm thanh theo Điều 183 BLTTHS)\n\n"
            f"Hồi {now.strftime('%H giờ %M phút, ngày %d/%m/%Y')}, tại Buồng hỏi cung Cơ quan An ninh điều tra.\n"
            f"- Giảng viên hướng dẫn: Phan Hải Long - Khoa An ninh điều tra (C500).\n"
            f"- Học viên thực hành hỏi cung: {st['full_name']} (NS: {st['dob']} | Lớp: {st['class_name']} | SBD: {st['student_id']}).\n"
            f"- Bị can: {case_data['suspect']} | Tội danh: {self.current_crime}\n"
            f"- Giải thích quyền & nghĩa vụ (Điều 60 BLTTHS): {'Đã thực hiện đầy đủ' if self.procedure_explained else 'Chưa thực hiện'}\n"
            f"- Mã băm SHA-256 tệp ghi âm, ghi hình: {audio_hash}\n"
            f"--------------------------------------------------------------------------------------------------------\n"
            f"{self.txt_interrogation_log.get('1.0', tk.END)}\n"
            f"========================================================================================================\n"
        )
        self.txt_final_audit.insert(tk.END, minutes)
        self.txt_final_audit.see(tk.END)

    def open_quick_save_dialog(self):
        self.notebook.select(self.tab_audit)
        self.evaluate_live_session()
        choice = messagebox.askyesnocancel(
            "Lưu kết quả thực hành của Học viên",
            f"Học viên: {self.student_info['full_name']} (SBD: {self.student_info['student_id']})\n\n"
            f"• Bấm [YES] để xuất Báo cáo & Trình tự thực hành ra file WORD (.doc)\n"
            f"• Bấm [NO] để xuất Bảng điểm & Trình tự thực hành ra file EXCEL (.csv)\n"
            f"• Bấm [CANCEL] để quay lại màn hình"
        )
        if choice is True:
            self.export_to_word_doc()
        elif choice is False:
            self.export_to_excel_csv()

    def export_to_excel_csv(self):
        self.evaluate_live_session()
        st = self.student_info
        sc = self._compute_scores()
        safe_sbd = re.sub(r"[^A-Za-z0-9_-]", "_", st["student_id"])

        file_path = filedialog.asksaveasfilename(
            title="Xuất Kết quả & Trình tự thực hành của Học viên ra Excel (.csv)",
            defaultextension=".csv",
            filetypes=[("Microsoft Excel CSV (UTF-8 BOM)", "*.csv"), ("Tất cả các tệp", "*.*")],
            initialfile=f"KetQua_Excel_{safe_sbd}_{datetime.now().strftime('%Y%m%d_%H%M')}.csv"
        )
        if not file_path:
            return

        with open(file_path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(["HỌC VIỆN AN NINH NHÂN DÂN - KHOA AN NINH ĐIỀU TRA (C500)"])
            writer.writerow(["BÁO CÁO KẾT QUẢ THỰC HÀNH & TRÌNH TỰ TÁC NGHIỆP CỦA HỌC VIÊN"])
            writer.writerow([])
            writer.writerow(["I. THÔNG TIN HỌC VIÊN"])
            writer.writerow(["Họ và tên học viên", st["full_name"], "Ngày sinh", st["dob"]])
            writer.writerow(["Lớp / Đơn vị", st["class_name"], "Số báo danh", st["student_id"]])
            writer.writerow(["Thời gian đăng nhập", st["login_time"], "Thời gian xuất báo cáo", datetime.now().strftime("%d/%m/%Y %H:%M:%S")])
            writer.writerow([])
            writer.writerow(["II. KẾT QUẢ CHẤM ĐIỂM TỰ ĐỘNG (THANG 100)"])
            writer.writerow(["Tội danh thực hành", self.current_crime])
            writer.writerow(["Động cơ phạm tội", self.cmb_motive.get()])
            writer.writerow(["1. Thủ tục Tố tụng (Đ.60 & Đ.183 BLTTHS)", f"{sc['score_proc']}/20"])
            writer.writerow(["2. Mở khóa Vật chứng số SHA-256 (Đ.107 BLTTHS)", f"{sc['score_forensic']}/20 ({sc['unlocked_cnt']}/10 vật chứng)"])
            writer.writerow(["3. Nghệ thuật Công bố Vật chứng", f"{sc['score_ev_use']}/25 ({len(self.presented_evidences)}/10 đã tung)"])
            writer.writerow(["4. Làm rõ Động cơ & Mục đích phạm tội", f"{sc['score_purpose']}/20"])
            writer.writerow(["5. Khuất phục Tâm lý Bị can AI", f"{sc['score_psych']}/15 (Ngoan cố còn {self.resistance_score}%)"])
            writer.writerow(["6. Điểm trừ vi phạm gợi cung/mớm cung", f"-{sc['penalty']}"])
            writer.writerow(["TỔNG ĐIỂM", sc["total"], "XẾP LOẠI", sc["rank"]])
            writer.writerow([])
            writer.writerow(["III. TRÌNH TỰ CÁC BƯỚC HỌC VIÊN ĐÃ THỰC HÀNH TRÊN PHẦN MỀM"])
            writer.writerow(["Bước STT", "Thời gian", "Phân hệ tác nghiệp", "Hành động của Học viên", "Nội dung chi tiết / Câu hỏi / Vật chứng", "Kết quả đánh giá"])
            for act in self.student_action_log:
                writer.writerow([act["step"], act["time"], act["module"], act["action"], act["detail"], act["result"]])

        messagebox.showinfo("Xuất Excel thành công", f"Đã lưu Bảng điểm & Trình tự thực hành ra file Excel tại:\n{file_path}")

    def export_to_word_doc(self):
        self.evaluate_live_session()
        st = self.student_info
        sc = self._compute_scores()
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        safe_sbd = re.sub(r"[^A-Za-z0-9_-]", "_", st["student_id"])

        file_path = filedialog.asksaveasfilename(
            title="Xuất Hồ sơ Đánh giá Học viên & Biên bản Hỏi cung ra Word (.doc)",
            defaultextension=".doc",
            filetypes=[("Microsoft Word Document (.doc)", "*.doc"), ("Tất cả các tệp", "*.*")],
            initialfile=f"HoSo_Word_{safe_sbd}_{datetime.now().strftime('%Y%m%d_%H%M')}.doc"
        )
        if not file_path:
            return

        rows_html = ""
        for act in self.student_action_log:
            rows_html += (
                f"<tr>"
                f"<td style='text-align:center;'>{act['step']}</td>"
                f"<td style='text-align:center;'>{act['time']}</td>"
                f"<td>{act['module']}</td>"
                f"<td><b>{act['action']}</b></td>"
                f"<td>{act['detail']}</td>"
                f"<td>{act['result']}</td>"
                f"</tr>"
            )

        log_html = self.txt_interrogation_log.get("1.0", tk.END).replace("\n", "<br/>")

        html_doc = f"""<html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>
<head><meta charset='utf-8'><title>Báo cáo Thực hành Điều tra An ninh</title>
<style>
  body {{ font-family: 'Times New Roman', serif; font-size: 13pt; line-height: 1.4; }}
  h1, h2, h3 {{ text-align: center; margin: 4px 0; }}
  table {{ width: 100%; border-collapse: collapse; margin-top: 10px; }}
  th, td {{ border: 1px solid #000000; padding: 6px; font-size: 11.5pt; }}
  th {{ background-color: #D9E1F2; font-weight: bold; }}
</style>
</head>
<body>
  <h3>HỌC VIỆN AN NINH NHÂN DÂN - KHOA AN NINH ĐIỀU TRA (C500)</h3>
  <h2>PHIẾU ĐÁNH GIÁ KẾT QUẢ THỰC HÀNH & BIÊN BẢN HỎI CUNG BỊ CAN</h2>
  <hr/>
  <p><b>I. THÔNG TIN HỌC VIÊN THỰC HÀNH:</b></p>
  <ul>
    <li><b>Họ và tên học viên:</b> {st['full_name']} &nbsp;&nbsp;|&nbsp;&nbsp; <b>Ngày tháng năm sinh:</b> {st['dob']}</li>
    <li><b>Lớp / Chuyên ngành:</b> {st['class_name']} &nbsp;&nbsp;|&nbsp;&nbsp; <b>Số báo danh (SBD):</b> {st['student_id']}</li>
    <li><b>Thời gian thực hành:</b> Bắt đầu lúc {st['login_time']} — Kết thúc lúc {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}</li>
  </ul>

  <p><b>II. TÌNH HUỐNG VỤ ÁN & KẾT QUẢ CHẤM ĐIỂM (THANG ĐIỂM 100):</b></p>
  <ul>
    <li><b>Tội danh thụ lý:</b> {self.current_crime}</li>
    <li><b>Bị can mô phỏng:</b> {case_data['suspect']}</li>
    <li><b>Động cơ phạm tội thực tế:</b> {self.cmb_motive.get()}</li>
    <li><b>Tổng điểm đạt được:</b> <span style='color:#C00000; font-size:15pt;'><b>{sc['total']} / 100 điểm</b></span> — <b>Xếp loại:</b> {sc['rank']}</li>
  </ul>

  <table>
    <tr><th>Tiêu chí đánh giá nghiệp vụ An ninh điều tra</th><th>Điểm đạt</th><th>Chi tiết thực hiện</th></tr>
    <tr><td>1. Tuân thủ Thủ tục Tố tụng (Điều 60 & Điều 183 BLTTHS)</td><td style='text-align:center;'>{sc['score_proc']} / 20</td><td>Giải thích quyền bị can & thông báo ghi âm, ghi hình</td></tr>
    <tr><td>2. Mở khóa & Kiểm định Kho 10 Vật chứng SHA-256 (Đ.107 BLTTHS)</td><td style='text-align:center;'>{sc['score_forensic']} / 20</td><td>Đã mở khóa {sc['unlocked_cnt']} / 10 vật chứng</td></tr>
    <tr><td>3. Nghệ thuật Công bố Vật chứng đúng thời điểm</td><td style='text-align:center;'>{sc['score_ev_use']} / 25</td><td>Đã công bố {len(self.presented_evidences)} / 10 vật chứng</td></tr>
    <tr><td>4. Đấu tranh làm rõ Động cơ & Mục đích phạm tội</td><td style='text-align:center;'>{sc['score_purpose']} / 20</td><td>Làm rõ động cơ tiền bạc / bị dụ dỗ / mục đích</td></tr>
    <tr><td>5. Khuất phục Ma trận Tâm lý Bị can AI</td><td style='text-align:center;'>{sc['score_psych']} / 15</td><td>Chỉ số ngoan cố giảm còn {self.resistance_score}%</td></tr>
    <tr><td>6. Điểm trừ vi phạm Tố tụng (Gợi cung / Mớm cung)</td><td style='text-align:center;'>-{sc['penalty']}</td><td>Vi phạm {self.leading_question_violations} lần</td></tr>
  </table>

  <p><b>III. BẢNG TRÌNH TỰ CÁC BƯỚC HỌC VIÊN ĐÃ THỰC HIỆN TRONG QUÁ TRÌNH DÙNG PHẦN MỀM:</b></p>
  <table>
    <tr><th>Bước</th><th>Thời gian</th><th>Phân hệ</th><th>Hành động thực hiện</th><th>Nội dung chi tiết</th><th>Kết quả</th></tr>
    {rows_html}
  </table>

  <p><b>IV. TOÀN VĂN NHẬT KÝ & BIÊN BẢN BUỒNG HỎI CUNG GHI ÂM, GHI HÌNH:</b></p>
  <div style='border:1px solid #333; padding:10px; background:#F9FAFB; font-size:11pt;'>{log_html}</div>

  <br/>
  <table style='border:none;'>
    <tr style='border:none;'>
      <td style='border:none; text-align:center; width:50%;'><b>HỌC VIÊN THỰC HÀNH</b><br/><i>(Ký, ghi rõ họ tên)</i><br/><br/><br/><b>{st['full_name']}</b></td>
      <td style='border:none; text-align:center; width:50%;'><b>GIẢNG VIÊN ĐÁNH GIÁ</b><br/><i>(Ký, ghi rõ họ tên)</i><br/><br/><br/><b>Phan Hải Long</b></td>
    </tr>
  </table>
</body></html>"""

        with open(file_path, "w", encoding="utf-8") as f:
            f.write(html_doc)

        # ==============================================================================
# BỘ MÁY NÂNG CẤP 4.000 CÂU HỎI ĐTV - BỊ CAN (25 CHỦ ĐỀ TỪ KHÓA)
# & HỆ THỐNG TĂNG ĐỘ KHÓ ĐẤU TRÍ HỎI CUNG (HARDCORE INTERROGATION ENGINE)
# ==============================================================================

QA_25_CATEGORIES = [
    # 10 Chủ đề nền tảng (1.000 câu)
    "01. Bản thân, Lý lịch, Sức khỏe & Tâm lý cá nhân (160 câu)",
    "02. Gia đình, Hậu phương & Trách nhiệm người thân (160 câu)",
    "03. Sự nghiệp, Học vấn, Công việc & Quan hệ cơ quan (160 câu)",
    "04. Tiền tài, Nợ nần, Thù lao USDT/Tiền mặt & Tài sản (160 câu)",
    "05. Chối tội, Đổ lỗi khách quan & Phủ nhận lỗi cố ý (160 câu)",
    "06. Lươn lẹo, Vòng vo, Giả quên, Giả bệnh & Bắt bẻ (160 câu)",
    "07. Bị dụ dỗ, Lừa gạt, Thao túng & Bị đe dọa khống chế (160 câu)",
    "08. Công cụ, Thiết bị số, Mật khẩu & Xóa dấu vết (160 câu)",
    "09. Đồng phạm, Đầu mối chỉ đạo & Mạng lưới liên lạc (160 câu)",
    "10. Đấu tranh 10 Vật chứng (EV01-EV10) & Khoan hồng (160 câu)",
    # 15 Chủ đề Từ khóa Thực chiến Chuyên sâu bổ sung (+3.000 câu -> Tổng 4.000 câu/ví dụ)
    "11. [TỪ KHÓA: THỜI GIAN / KHI NÀO / MẤY GIỜ] Truy vấn mốc thời gian gây án (160 câu)",
    "12. [TỪ KHÓA: VỢ / CHỒNG / CON CÁI] Khai thác tâm lý vợ con & gia đình nhỏ (160 câu)",
    "13. [TỪ KHÓA: BAO NHIÊU NGƯỜI / MẤY NGƯỜI] Truy xét quy mô, quân số nhóm (160 câu)",
    "14. [TỪ KHÓA: PHẠM TỘI VỚI AI / CÙNG AI] Làm rõ kẻ chủ mưu & người giúp sức (160 câu)",
    "15. [TỪ KHÓA: Ở ĐÂU / ĐỊA ĐIỂM NÀO] Khóa chặt hiện trường, điểm hẹn, nơi giấu đồ (160 câu)",
    "16. [TỪ KHÓA: NHƯ THẾ NÀO / BẰNG CÁCH NÀO] Bóc tách phương thức, thủ đoạn (160 câu)",
    "17. [TỪ KHÓA: BAO NHIÊU TIỀN / CHIA CHÁC] Truy thu dòng tiền ngầm & tỷ lệ ăn chia (160 câu)",
    "18. [TỪ KHÓA: BỐ MẸ / ANH EM / HỌ HÀNG] Khai thác truyền thống & hậu phương quê nhà (160 câu)",
    "19. [TỪ KHÓA: NGƯỜI YÊU / BỒ / QUAN HỆ BÍ MẬT] Điểm yếu tình cảm & nơi cất giấu phụ (160 câu)",
    "20. [TỪ KHÓA: BẠN BÈ / ĐỒNG NGHIỆP / CẤP TRÊN] Quan hệ xã hội & người liên quan (160 câu)",
    "21. [TỪ KHÓA: NGOẠI PHẠM / KHÔNG CÓ MẶT] Đập tan chứng cứ ngoại phạm giả tạo (160 câu)",
    "22. [TỪ KHÓA: ĐIỆN THOẠI / ZALO / TELEGRAM / SIM] Khôi phục tin nhắn & nhật ký gọi (160 câu)",
    "23. [TỪ KHÓA: PHẢN CUNG / VU KHỐNG / CÃI] Khắc chế thủ đoạn lật kèo, đổ vấy ĐTV (160 câu)",
    "24. [TỪ KHÓA: GIÁM ĐỊNH / VÂN TAY / MÃ BĂM] Đấu tranh bằng khoa học hình sự (160 câu)",
    "25. [TỪ KHÓA: LẬP CÔNG / ĐỐI CHẤT / TỰ KHAI] Chốt biên bản nhận tội & truy bắt nóng (160 câu)"
]

# Cấu hình 4 Cấp độ Khó của Ví dụ Thực hành
DIFFICULTY_LEVELS = [
    (
        "Độ khó 1: Cơ bản (Huấn luyện nhập môn — Bị can dễ dao động)",
        {"res_Drop_mult": 1.0, "regen_on_weak": 0, "min_ev_to_break": 2, "require_locks": 1, "shield_floor": 0}
    ),
    (
        "Độ khó 2: Nâng cao (Thực tế điều tra — Có chứng cứ ngoại phạm giả, cần 4 vật chứng)",
        {"res_Drop_mult": 0.75, "regen_on_weak": 5, "min_ev_to_break": 4, "require_locks": 3, "shield_floor": 35}
    ),
    (
        "Độ khó 3: Khó - Chuyên sâu (Đối tượng sừng sỏ — Tự hồi phục ngoan cố, cần 6 vật chứng & 4 chốt tâm lý)",
        {"res_Drop_mult": 0.55, "regen_on_weak": 10, "min_ev_to_break": 6, "require_locks": 4, "shield_floor": 48}
    ),
    (
        "Độ khó 4: Đặc biệt Khó - Đấu trí Đỉnh cao C500 (Phản tình báo/Lươn lẹo tột cùng — Cần 8 vật chứng & đủ 5 chốt)",
        {"res_Drop_mult": 0.40, "regen_on_weak": 15, "min_ev_to_break": 8, "require_locks": 5, "shield_floor": 58}
    )
]

_QA_4000_CACHE = {}


def generate_4000_qa_for_case(crime_title: str, cdata: dict) -> list:
    """
    Sinh tự động 4.000 cặp Câu hỏi ĐTV & Câu trả lời Bị can (25 Chủ đề x 8 Tình huống hạt nhân x 20 Mẫu hỏi truy xét = 4.000 câu).
    Tích hợp dày đặc từ khóa: thời gian, khi nào, mấy giờ, vợ, con, bao nhiêu người, phạm tội với ai, ở đâu, bao nhiêu tiền...
    """
    if crime_title in _QA_4000_CACHE:
        return _QA_4000_CACHE[crime_title]

    suspect_full = cdata.get("suspect", "Bị can")
    suspect_name = suspect_full.split("(")[0].strip()
    role_desc = suspect_full.split("-")[1].replace(")", "").strip() if "-" in suspect_full else "đối tượng trong vụ án"
    short_article = crime_title.split(" - ")[0].strip()
    profile_text = cdata.get("profile", "")
    must_prove = cdata.get("must_prove", "")
    ev_list = cdata.get("evidences", [("EV01", "Dữ liệu điện tử thu giữ")])

    # 20 Mẫu câu hỏi truy vấn sắc bén của Điều tra viên An ninh (25 Chủ đề x 8 Hạt nhân x 20 Mẫu = 4.000 câu)
    interrogator_templates_20 = [
        ("Yêu cầu bị can {name} khai rõ: ", "?"),
        ("Cơ quan An ninh điều tra hỏi thẳng bị can {name}: ", "? Đề nghị trả lời chính xác!"),
        ("Bị can {name} hãy suy nghĩ kỹ trước máy ghi âm, ghi hình và cho biết: ", "?"),
        ("Tại sao khi ĐTV hỏi về ", ", bị can {name} lại ấp úng và khai báo vòng vo?"),
        ("Đối chiếu với hồ sơ vụ án '{article}', yêu cầu bị can {name} làm rõ chi tiết: ", "?"),
        ("Bị can {name} đừng lươn lẹo nữa, hãy trả lời trực diện: ", "?"),
        ("Trong lời khai trước còn mâu thuẫn, yêu cầu bị can {name} xác nhận lại: ", "?"),
        ("Với vị trí là {role}, bị can {name} giải thích thế nào về việc: ", "?"),
        ("Cơ quan điều tra đã có tài liệu xác minh, hỏi bị can {name} lần cuối: ", "?"),
        ("Đề nghị bị can {name} trình bày trung thực từ đầu đến cuối về: ", "?"),
        ("Bị can {name} cho rằng mình khai thật, vậy hãy nói rõ: ", "?"),
        ("Trước các tài liệu trinh sát kỹ thuật, bị can {name} còn giấu giếm gì về: ", "?"),
        ("Yêu cầu bị can {name} nhìn thẳng vào sự thật và khai báo: ", "?"),
        ("Để làm rõ yếu tố cấu thành tội '{article}', hỏi bị can {name}: ", "?"),
        ("Bị can {name} có dám đối chất trực tiếp về chi tiết: ", " hay không?"),
        ("Nếu bị can {name} muốn hưởng khoan hồng theo Điều 51 BLHS, hãy khai rõ: ", "?"),
        ("Tại sao chứng cứ điện tử thu giữ lại chứng minh ngược lại lời khai của bị can {name} về: ", "?"),
        ("Hỏi bị can {name}, ai đã xúi giục hoặc bàn bạc với bị can trong vấn đề: ", "?"),
        ("Bị can {name} hãy cung cấp thông tin chính xác từng ngày, từng giờ đối với: ", "?"),
        ("Yêu cầu bị can {name} chốt lại lời khai vào biên bản hỏi cung về nội dung: ", "?")
    ]

    # 25 Chủ đề x 8 Tình huống hạt nhân giàu từ khóa (200 hạt nhân x 20 biến thể = 4.000 câu)
    cores_25 = {
        # --- CHỦ ĐỀ 1 -> 10: NỀN TẢNG ---
        QA_25_CATEGORIES[0]: [
            ("nhân thân, lai lịch, quê quán và quá trình sinh sống của bản thân", ["nhân thân", "lai lịch", "quê quán", "bản thân", "tên tuổi"],
             f"Lý lịch của tôi là {suspect_full}, công an xã/phường nắm rõ cả rồi, tôi sống đàng hoàng chứ không phải tội phạm chuyên nghiệp!",
             f"Tôi là {suspect_name}, trước đây có nhân thân tốt nhưng vì thiếu bản lĩnh nên mới vướng vào vụ '{short_article}' này...",
             f"Tôi là {suspect_full}. Tôi xin thành khẩn khai báo toàn bộ nhân thân và nhận lỗi về hành vi vi phạm {crime_title}."),
            ("tình trạng sức khỏe, tinh thần và mức độ tỉnh táo hiện tại của bản thân", ["sức khỏe", "tinh thần", "mệt", "ốm", "đau đầu", "tỉnh táo"],
             "Hôm nay tôi mất ngủ, huyết áp lên cao và đầu óc quay cuồng lắm, tôi chưa nhớ được chi tiết đâu!",
             "Tôi hơi căng thẳng và lo sợ mức án nặng nhưng sức khỏe vẫn đủ để tiếp tục trả lời Điều tra viên...",
             "Sức khỏe và tinh thần tôi hoàn toàn tỉnh táo, tôi xin tự nguyện khai báo thành khẩn mọi tình tiết."),
            ("tiền án, tiền sự và những vi phạm hành chính trước đây của bản thân", ["tiền án", "tiền sự", "vi phạm trước đây", "xử phạt", "kỷ luật"],
             "Quá khứ của tôi không liên quan gì đến hồ sơ vụ án này, đề nghị cán bộ không nhắc lại!",
             "Tôi từng có sai phạm nhỏ trước đây nhưng do chủ quan không sửa đổi nên lần này trượt dài hơn...",
             "Tôi xin khai trung thực toàn bộ các vi phạm trước đây của bản thân mà không giấu giếm."),
            ("thói quen sinh hoạt cá nhân hàng ngày và thời gian thức khuya lên mạng", ["thói quen", "sinh hoạt", "thức khuya", "hàng ngày"],
             "Tôi thức khuya chỉ để xem phim, đọc báo giải trí chứ không làm việc mờ ám gì!",
             "Tôi thường lợi dụng khung giờ từ 23h đêm đến 3h sáng khi cả nhà đã ngủ say để mở máy thực hiện...",
             "Tôi xin khai rõ quy luật sinh hoạt và các khung giờ ban đêm tôi dùng để thực hiện hành vi phạm tội."),
            ("nhận thức của bản thân về mức độ nguy hiểm của hành vi đối với an ninh quốc gia", ["nhận thức", "nguy hiểm", "biết sai", "hiểu biết pháp luật"],
             f"Tôi là dân thường làm sao hiểu hết câu chữ của {short_article}, tôi tưởng việc đó chỉ bị nhắc nhở thôi!",
             "Lúc làm tôi cũng cảm nhận được việc này rất nhạy cảm và trái pháp luật, nhưng vì tham tiền nên cố nhắm mắt làm...",
             f"Tôi nhận thức rõ hành vi của mình là đặc biệt nguy hiểm, xâm phạm trực tiếp đến {crime_title}."),
            ("điểm yếu tính cách của bản thân (tham tiền, sĩ diện, cả tin, nóng nảy)", ["tính cách", "điểm yếu", "tham tiền", "cả tin", "sĩ diện"],
             "Tôi chẳng có điểm yếu gì để ai lợi dụng cả, mọi chuyện là do hoàn cảnh xô đẩy thôi!",
             "Chính vì tôi vừa hám tiền nhanh vừa sĩ diện hão nên mới bị các đối tượng nắm thóp và dẫn dắt...",
             "Tôi tự nhận thấy sự suy thoái đạo đức, lòng tham và tính cả tin của bản thân là nguồn cơn dẫn đến tội lỗi."),
            ("các tài khoản mạng xã hội cá nhân và biệt danh (Nickname) bản thân hay dùng", ["nickname", "biệt danh", "tài khoản cá nhân", "mạng xã hội"],
             "Tôi chỉ dùng duy nhất một tài khoản tên thật, còn mấy cái biệt danh mật mã kia là của ai tôi không biết!",
             "Tôi có đặt biệt danh ẩn danh trên mạng để giao dịch nhằm tránh bị người quen phát hiện...",
             "Tôi xin khai toàn bộ danh sách tài khoản, biệt danh ẩn danh do chính tôi tạo lập và sử dụng."),
            ("diễn biến tâm lý của bản thân ngay khi bị Cơ quan An ninh điều tra bắt giữ", ["khi bị bắt", "tâm lý lúc bị bắt", "hoảng sợ", "bắt giữ"],
             "Lúc bị bắt tôi rất bất ngờ vì tôi nghĩ mình có làm gì hại đến ai đâu!",
             "Thực sự lúc nghe đọc lệnh bắt và khám xét, chân tay tôi bủn rủn vì biết cái kim trong bọc lâu ngày cũng lòi ra...",
             "Ngay từ khi bị bắt, tôi đã biết mình không thể trốn tránh pháp luật và mong muốn hợp tác để chuộc lỗi.")
        ],

        QA_25_CATEGORIES[1]: [
            ("hoàn cảnh gia đình hiện tại và gánh nặng kinh tế trong nhà", ["hoàn cảnh gia đình", "kinh tế gia đình", "gánh nặng", "nhà cửa"],
             "Chuyện kinh tế gia đình tôi tự lo được, không liên quan gì đến việc điều tra!",
             "Gia đình tôi đang gánh khoản nợ lớn, chi phí sinh hoạt đè nặng lên vai tôi mỗi tháng...",
             "Tôi xin trình bày trung thực hoàn cảnh gia đình nhưng không lấy đó làm lý do để chối bỏ trách nhiệm hình sự."),
            ("việc người thân trong gia đình có ai biết hoặc tham gia vào vụ việc này không", ["người nhà có biết", "gia đình tham gia", "người thân biết không"],
             "Tôi làm gì bên ngoài không bao giờ kể với người nhà, gia đình tôi hoàn toàn không biết gì!",
             "Người nhà tôi thấy tôi có tiền bất thường thì có hỏi nhưng tôi nói dối là tiền làm ăn hợp pháp...",
             "Tôi xin cam đoan mọi người trong gia đình hoàn toàn không biết và không đồng phạm với tôi."),
            ("sự khuyên can của gia đình khi thấy bị can có biểu hiện bất thường", ["gia đình khuyên can", "nhắc nhở", "vợ khuyên", "mẹ khuyên"],
             "Tôi sống bình thường nên chẳng ai trong nhà phải khuyên can gì cả!",
             "Người thân đã nhiều lần cảnh báo tôi đừng dính vào những người không rõ lai lịch trên mạng nhưng tôi không nghe...",
             "Tôi rất hối hận vì đã bỏ ngoài tai những lời khuyên can đẫm nước mắt của người thân trong gia đình."),
            ("tác động của vụ án đối với danh dự, cuộc sống của gia đình tại địa phương", ["danh dự gia đình", "hàng xóm", "địa phương", "tai tiếng"],
             "Chưa có kết luận của Tòa thì chưa ai có quyền đánh giá gia đình tôi!",
             "Nghĩ đến cảnh gia đình ở quê phải cúi mặt trước bà con lối xóm vì tội lỗi của tôi, tôi đau đớn lắm...",
             "Tôi vô cùng ân hận vì đã làm tổn hại danh dự gia đình và mong sớm được cải tạo tốt để bù đắp."),
            ("việc gửi tiền thu lợi bất chính về cho gia đình trả nợ hoặc cất giữ", ["gửi tiền về nhà", "đưa tiền cho gia đình", "nhờ người nhà giữ tiền"],
             "Tiền tôi gửi về nhà 100% là tiền lương sạch của tôi!",
             "Tôi có trộn lẫn tiền nhận được từ vụ án này với tiền lương để chuyển về cho người nhà trả nợ ngân hàng...",
             "Tôi xin khai rõ từng khoản tiền bất chính đã chuyển về gia đình và xin vận động gia đình nộp lại toàn bộ."),
            ("nỗi sợ các đối tượng bên ngoài trả thù hoặc uy hiếp sự an toàn của gia đình", ["trả thù gia đình", "đe dọa người nhà", "bảo vệ gia đình"],
             "Không ai đe dọa gia đình tôi hết!",
             "Bọn chúng đã chụp ảnh cổng nhà tôi gửi qua tin nhắn để dọa nếu tôi khai ra chúng thì gia đình tôi sẽ không yên...",
             "Được Cơ quan An ninh điều tra cam kết bảo vệ an toàn tuyệt đối cho gia đình, tôi xin khai báo toàn bộ không giấu giếm."),
            ("việc cất giấu tài liệu, USB hoặc thiết bị phạm tội tại nhà người thân", ["giấu ở nhà người thân", "cất ở quê", "gửi đồ ở nhà"],
             "Ở nhà người thân tôi không có bất kỳ món đồ nào của tôi cả!",
             "Tôi có đem một chiếc hộp khóa kín về gửi ở góc tủ nhà người thân và dặn không ai được mở ra...",
             "Tôi xin chỉ rõ vị trí cất giấu tài liệu và thiết bị dự phòng tại nhà người thân để Cơ quan điều tra thu hồi."),
            ("nguyện vọng được liên hệ với gia đình để khắc phục hậu quả vụ án", ["liên hệ gia đình", "khắc phục hậu quả", "nộp lại tiền"],
             "Tôi không làm sai nên không có gì phải bảo gia đình khắc phục!",
             "Xin Điều tra viên cho phép tôi viết thư về cho gia đình để gom tiền nộp khắc phục hậu quả giúp tôi...",
             "Tôi xin viết đơn đề nghị gia đình nộp lại 100% số tiền thu lợi bất chính ngay trong hôm nay.")
        ],

        QA_25_CATEGORIES[2]: [
            ("công việc, chức vụ, nghề nghiệp chuyên môn ({role}) trước khi phạm tội", ["nghề nghiệp", "chức vụ", "công việc", "sự nghiệp", "chuyên môn"],
             f"Tôi làm nghề {role_desc} hoàn toàn đúng pháp luật, không có gì khuất tất!",
             f"Với công việc là {role_desc}, đáng lẽ tôi phải tuân thủ pháp luật nhưng tôi lại dùng chuyên môn của mình đi lệch hướng...",
             f"Tôi thừa nhận đã lợi dụng trình độ chuyên môn và vị trí {role_desc} để thực hiện hành vi phạm tội."),
            ("việc lợi dụng quyền hạn, vị trí công tác để tiếp cận thông tin mật hoặc hệ thống", ["lợi dụng chức vụ", "lợi dụng quyền hạn", "tiếp cận thông tin mật"],
             "Mọi việc tôi làm ở cơ quan đều nằm trong phạm vi phân công nhiệm vụ bình thường!",
             "Vì ở vị trí đó không ai kiểm tra chéo nên tôi đã tự ý vượt quyền để truy cập và lấy thông tin...",
             "Tôi xin nhận tội đã lợi dụng trực tiếp vị trí công tác và sơ hở quản lý để thực hiện hành vi vi phạm."),
            ("mâu thuẫn thu nhập, đãi ngộ hoặc bất mãn trong sự nghiệp dẫn đến vi phạm", ["bất mãn", "lương thấp", "đãi ngộ", "thăng tiến"],
             "Tôi hoàn toàn hài lòng với công việc, không có bất mãn gì cả!",
             "Lúc đó tôi thấy thu nhập không đủ trang trải lại thêm bức xúc cá nhân trong công việc nên dễ bị mua chuộc...",
             "Tôi nhận thức được rằng sự bất mãn và lòng tham cá nhân đã làm tôi phản bội lại trách nhiệm nghề nghiệp."),
            ("các chuyến công tác, hội thảo hoặc khóa đào tạo có tiếp xúc với đối tượng nghi vấn", ["chuyến công tác", "hội thảo", "tu nghiệp", "đào tạo"],
             "Đi công tác hay hội thảo thì gặp hàng trăm người, tôi nhớ làm sao được ai với ai!",
             "Chính trong đợt giao lưu chuyên môn đó, đối tượng đã chủ động làm quen, xin số điện thoại rồi giữ liên lạc ngầm với tôi...",
             "Tôi xin khai chi tiết thời gian, địa điểm và danh tính người đã móc nối với tôi qua các hoạt động công tác."),
            ("việc sử dụng con dấu, giấy tờ hoặc thiết bị của cơ quan vào việc riêng", ["con dấu cơ quan", "thiết bị cơ quan", "máy tính đơn vị"],
             "Tôi không bao giờ mang đồ đạc hay giấy tờ của cơ quan ra làm việc riêng!",
             "Tôi đã lén sử dụng thiết bị và danh nghĩa công tác tại đơn vị vào ngoài giờ hành chính để phục vụ việc này...",
             "Tôi xin khai nhận toàn bộ những lần sử dụng trái phép tài nguyên, thiết bị và tài liệu của cơ quan."),
            ("các doanh nghiệp 'sân sau' hoặc công ty bình phong do bị can lập ra", ["sân sau", "công ty bình phong", "công ty ma", "pháp nhân giả"],
             "Các công ty đó hoạt động thương mại bình thường theo Luật Doanh nghiệp!",
             "Thực chất công ty đó không có hoạt động sản xuất thật mà chỉ dùng để ký hợp đồng khống nhận tiền...",
             "Tôi xin giao nộp toàn bộ hồ sơ, con dấu của các pháp nhân bình phong được dựng lên để che giấu tội phạm."),
            ("quan hệ với các đối tác nước ngoài hoặc tổ chức quốc tế trong công việc", ["đối tác nước ngoài", "tổ chức quốc tế", "dự án nước ngoài"],
             "Đó chỉ là quan hệ hợp tác chuyên môn thông thường, không có gì liên quan đến an ninh quốc gia!",
             "Dưới danh nghĩa hợp tác dự án, họ đã yêu cầu tôi cung cấp những dữ liệu nội bộ vượt quá phạm vi cho phép...",
             "Tôi xin khai rõ bản chất sự câu kết với các đầu mối nước ngoài núp bóng hợp tác chuyên môn."),
            ("sự sụp đổ danh dự, sự nghiệp và bài học đắt giá của bản thân", ["sụp đổ sự nghiệp", "mất danh dự", "bài học"],
             "Mọi chuyện còn chờ phán quyết cuối cùng!",
             "Mất bao nhiêu năm học hành phấn đấu, giờ ngồi đây tôi mới thấy cái giá phải trả cho sự tham lam là quá đắt...",
             "Tôi vô cùng ân hận và xin dùng phần kiến thức chuyên môn của mình để hỗ trợ Cơ quan điều tra khắc phục hậu quả.")
        ],

        QA_25_CATEGORIES[3]: [
            ("nguồn gốc các khoản tiền lớn bất thường xuất hiện trong tài khoản và ví điện tử", ["nguồn tiền", "tiền bất thường", "tiền ở đâu ra", "tiền tài"],
             "Đó là tiền tôi chơi chứng khoán, đầu tư tiền ảo và vay bạn bè chứ không phải tiền phạm pháp!",
             "Những khoản tiền đó đúng là do phía bên kia chuyển cho tôi sau mỗi lần tôi hoàn thành yêu cầu của họ...",
             "Tôi xin thừa nhận 100% số tiền bất thường trong sao kê EV03 và EV07 là tiền thu lợi bất chính từ hành vi phạm tội."),
            ("các khoản nợ xấu, vay nặng lãi hoặc thua lỗ tài chính thúc đẩy bị can làm liều", ["nợ xấu", "vay nặng lãi", "thua lỗ", "áp lực nợ"],
             "Tôi không nợ nần ai đến mức phải đi phạm tội cả!",
             "Lúc đó tôi bị thua lỗ nặng gần 2 tỷ đồng, lãi mẹ đẻ lãi con nên khi họ đưa ra khoản tiền lớn là tôi nhắm mắt làm...",
             "Chính vì áp lực nợ nần và lòng tham vật chất mà tôi đã bất chấp pháp luật thực hiện hành vi này."),
            ("việc nhận thù lao qua tiền mã hóa USDT (TRC-20/ERC-20), Bitcoin hoặc Monero", ["usdt", "trc-20", "bitcoin", "monero", "tiền mã hóa", "ví crypto"],
             "Tôi không biết sử dụng ví tiền ảo USDT hay Monero gì cả!",
             "Họ hướng dẫn tôi cài đặt ví TronLink / Ledger để nhận USDT vì họ nói chuyển qua Blockchain sẽ không bị ngân hàng phong tỏa...",
             "Tôi xin cung cấp toàn bộ địa chỉ ví, lịch sử giao dịch On-chain và khóa cá nhân (Private Key) của các ví tiền mã hóa."),
            ("việc mua và sử dụng các tài khoản ngân hàng không chính chủ (tài khoản rác) để nhận tiền", ["tài khoản rác", "tài khoản không chính chủ", "mua tài khoản ngân hàng"],
             "Tôi chỉ dùng tài khoản mang tên tôi thôi!",
             "Tôi đã đặt mua 04 bộ tài khoản ngân hàng kèm SIM rác trên Telegram với giá 3 triệu đồng/bộ để nhận tiền trung gian...",
             "Tôi xin khai rõ danh sách các tài khoản ngân hàng không chính chủ mà tôi đã sử dụng để luân chuyển dòng tiền phạm tội."),
            ("các tài sản giá trị lớn (nhà đất, ô tô, vàng, sổ tiết kiệm) mua từ tiền phạm tội", ["mua nhà", "mua đất", "mua ô tô", "vàng", "sổ tiết kiệm"],
             "Tài sản của tôi đều hình thành từ nguồn thu nhập hợp pháp nhiều năm qua!",
             "Sau khi quy đổi tiền ảo ra tiền mặt, tôi đã đem mua 01 mảnh đất và gửi tiết kiệm dưới tên người nhà...",
             "Tôi xin tự nguyện kê khai toàn bộ tài sản hình thành từ nguồn tiền phạm tội để Cơ quan điều tra thu hồi."),
            ("cách thức quy đổi (rửa tiền) từ ngoại tệ/tiền mã hóa sang VNĐ qua các tiệm vàng hoặc sàn P2P", ["rửa tiền", "sàn p2p", "tiệm vàng", "đổi tiền mặt", "otc"],
             "Tôi không thực hiện giao dịch đổi tiền ngầm nào như vậy!",
             "Tôi chia nhỏ số USDT bán qua giao dịch P2P và nhờ một đầu mối OTC chuyển thành tiền mặt giao trực tiếp...",
             "Tôi xin khai chi tiết các điểm giao dịch OTC và sàn P2P đã giúp tôi quy đổi tiền phạm tội sang tiền mặt."),
            ("việc bị đối tượng cầm đầu cắt xén, giữ lại tiền công để ép làm tiếp vụ sau", ["cắt xén tiền", "giữ lại tiền công", "nợ tiền công"],
             "Tôi không làm thuê cho ai nên không có chuyện bị giữ tiền công!",
             "Mỗi lần làm xong chúng chỉ trả cho tôi 50% số tiền đã hứa, còn 50% chúng giữ lại làm con tin để ép tôi phải nhận nhiệm vụ tiếp theo...",
             "Tôi xin khai rõ thủ đoạn dùng tiền bạc để ràng buộc, khống chế của kẻ cầm đầu."),
            ("cam kết tự nguyện nộp lại toàn bộ số tiền thu lợi bất chính để hưởng tình tiết giảm nhẹ", ["nộp lại tiền", "thu hồi tài sản", "tự nguyện giao nộp"],
             "Tôi không có tiền bất chính để nộp!",
             "Nếu tôi nộp lại toàn bộ số tiền đã nhận thì mức án của tôi có được giảm nhẹ theo điểm b khoản 1 Điều 51 BLHS không cán bộ?",
             "Tôi xin cam kết giao nộp lại 100% số tiền thu lợi bất chính và toàn bộ công cụ phạm tội.")
        ],

        QA_25_CATEGORIES[4]: [
            ("thái độ ngoan cố chối tội hoàn toàn dù đã có quyết định khởi tố bị can", ["chối tội hoàn toàn", "kêu oan", "không nhận tội"],
             f"Tôi hoàn toàn không thực hiện hành vi '{short_article}', cơ quan điều tra bắt nhầm người rồi!",
             "Lúc đầu tôi cố sống cố chết chối tội vì nghĩ rằng nếu mình không nhận thì không ai kết tội được mình...",
             f"Trước hệ thống chứng cứ không thể chối cãi, tôi xin từ bỏ thái độ chối tội và thừa nhận hành vi vi phạm {crime_title}."),
            ("luận điệu 'chỉ làm vì tiền chứ không có mục đích chống chính quyền nhân dân'", ["chỉ làm vì tiền", "không có mục đích chính trị", "chối mục đích"],
             "Tôi chỉ biết ai trả tiền thì tôi làm công việc kỹ thuật/vận chuyển đó, tôi hoàn toàn không quan tâm chính trị hay chống Nhà nước!",
             "Dù mục đích cá nhân của tôi là kiếm tiền, nhưng tôi biết rõ sản phẩm và hành vi đó phục vụ trực tiếp cho hoạt động xâm phạm ANQG...",
             f"Tôi thừa nhận khi thực hiện [{profile_text}], tôi nhận thức rõ tính chất xâm phạm an ninh quốc gia nhưng vì tiền vẫn cố ý thực hiện."),
            ("việc đổ lỗi do say rượu, mất kiểm soát hoặc không làm chủ được hành vi lúc gây án", ["say rượu", "mất kiểm soát", "nóng giận nhất thời"],
             "Hôm đó tôi uống say quá nên làm bừa không ý thức được gì cả!",
             "Một chuỗi hành vi chuẩn bị công cụ, mã hóa dữ liệu và nhận tiền kéo dài nhiều tuần lễ thì không thể đổ lỗi cho việc say rượu nhất thời được...",
             "Tôi xin nhận hành vi của mình được thực hiện hoàn toàn có kế hoạch, có suy tính từ trước với lỗi cố ý trực tiếp."),
            ("luận điệu cho rằng thiết bị của mình bị người khác mượn dùng hoặc bị cài mã độc điều khiển", ["bị mượn máy", "máy bị điều khiển", "ai dùng máy tôi"],
             "Máy tính và điện thoại của tôi để ở bàn ai ra vào dùng chẳng được, chắc ai đó đã lén dùng máy của tôi!",
             "Nhưng trên máy có xác thực khuôn mặt/vân tay của riêng tôi và camera ghi nhận chỉ có một mình tôi ngồi thao tác lúc đó...",
             "Tôi xin thú nhận chính tôi là người trực tiếp điều khiển thiết bị, không có ai mượn máy hay cài mã độc cả."),
            ("việc chối bỏ chữ ký, chữ viết hoặc giọng nói của chính mình trong các tài liệu thu giữ", ["chối chữ ký", "giọng nói ghép", "không phải giọng tôi"],
             "Giọng nói trong băng ghi âm và chữ ký đó là do công nghệ AI ghép vào chứ không phải của tôi!",
             "Trước Kết luận giám định kỹ thuật hình sự về âm thanh sinh trắc học và chữ viết tại chứng cứ EV09 khẳng định 100% là của tôi, tôi không cãi được nữa...",
             "Tôi xin công nhận toàn bộ chữ viết, chữ ký và giọng nói trong các tài liệu chứng cứ đúng là của tôi."),
            ("sự ngụy biện rằng các thông tin mình phát tán/cung cấp 'đều lấy từ trên mạng Internet công khai'", ["lấy trên mạng", "thông tin công khai", "báo chí đã đăng"],
             "Mấy tài liệu đó trên mạng xã hội người ta đăng đầy ra, tôi chỉ tổng hợp lại thôi chứ có phải bí mật nhà nước đâu!",
             "Thực tế các văn bản đóng dấu Mật/Tối mật và dữ liệu nội bộ trong chứng cứ EV01, EV02 hoàn toàn chưa từng công khai trên mạng...",
             "Tôi thừa nhận đã trực tiếp thu thập, phát tán thông tin mật / thông tin sai sự thật bị pháp luật nghiêm cấm."),
            ("việc đổ trách nhiệm cho cấp dưới hoặc nhân viên kỹ thuật thực hiện", ["đổ cho cấp dưới", "nhân viên làm", "không chỉ đạo"],
             "Việc cụ thể là do mấy nhân viên bên dưới họ tự ý làm sai quy trình, tôi là quản lý làm sao sát sao hết được!",
             "Nhưng các nhân viên đó đã giao nộp tin nhắn và bút phê chỉ đạo trực tiếp từ tài khoản của tôi...",
             "Tôi xin nhận trách nhiệm là người trực tiếp chỉ đạo và kiểm duyệt toàn bộ các hành vi sai phạm đó."),
            ("thái độ im lặng tiêu cực, cúi mặt không trả lời câu hỏi của Điều tra viên", ["im lặng", "không trả lời", "cúi mặt", "bất hợp tác"],
             "Tôi không có gì để nói cả, cán bộ muốn ghi gì thì ghi!",
             "Tôi biết việc giữ thái độ im lặng tiêu cực khi chứng cứ đã rõ ràng chỉ làm tôi mất đi cơ hội được hưởng khoan hồng...",
             "Tôi xin chấm dứt thái độ bất hợp tác và trả lời đầy đủ, thành khẩn mọi câu hỏi của Điều tra viên.")
        ],

        QA_25_CATEGORIES[5]: [
            ("thủ đoạn trả lời lươn lẹo, hỏi một đằng trả lời một nẻo để đánh lạc hướng", ["lươn lẹo", "hỏi một đằng trả lời một nẻo", "đánh lạc hướng"],
             "Cán bộ hỏi chuyện ngày hôm đó thì tôi xin kể chuyện hồi năm ngoái tôi đi làm từ thiện ở vùng cao trước đã...",
             "Tôi cố tình nói chệch sang chuyện khác vì sợ nếu trả lời thẳng vào câu hỏi của Điều tra viên sẽ lộ ra mắt xích đồng phạm...",
             "Tôi xin thôi không vòng vo đánh lạc hướng nữa và xin trả lời thẳng vào đúng câu hỏi của Điều tra viên."),
            ("chiêu bài 'không nhớ, quên hết rồi' đối với các chi tiết về người nhận và số tiền", ["quên hết rồi", "không nhớ gì", "trí nhớ kém"],
             "Chuyện qua mấy tuần rồi làm sao tôi nhớ nổi là đã gặp ai và nhận bao nhiêu tiền!",
             "Một khoản tiền lớn hàng trăm triệu đồng mới nhận tuần trước thì không ai có thể quên được, chẳng qua tôi giả vờ quên để giấu...",
             "Thực ra tôi nhớ rất rõ từng chi tiết, tôi xin khai lại đầy đủ tên người giao nhận và số tiền chính xác."),
            ("thủ đoạn khai báo nhỏ giọt: thấy ĐTV đưa ra chứng cứ nào thì chỉ nhận đúng phần chứng cứ đó", ["khai nhỏ giọt", "đưa đến đâu nhận đến đó", "thăm dò chứng cứ"],
             "Vâng, có cái ảnh chụp màn hình này thì tôi nhận đúng cái ảnh này, còn những việc khác không có ảnh thì tôi không làm!",
             "Tôi định dùng chiến thuật 'cắt khúc' — công an chứng minh được khúc nào thì chỉ nhận khúc đó, nhưng không ngờ ĐTV có đủ 10 vật chứng khép kín...",
             "Tôi xin chủ động khai báo toàn bộ chuỗi hành vi từ đầu đến cuối chứ không khai nhỏ giọt theo từng vật chứng nữa."),
            ("hành vi giả vờ lên cơn đau tim, khó thở, co giật ngay khi ĐTV chạm đến chứng cứ tử huyệt", ["giả vờ đau tim", "co giật", "khó thở", "giả ốm"],
             "Ái chà, ngực tôi đau nhói quá, chân tay tê cứng hết rồi, cho tôi đi bệnh viện cấp cứu ngay!",
             "Khi bác sĩ trại tạm giam vừa kiểm tra xác nhận nhịp tim, huyết áp của tôi hoàn toàn bình thường, tôi biết màn kịch giả bệnh đã bị bóc mẽ...",
             "Tôi xin lỗi Điều tra viên, vì quá hoảng sợ trước chứng cứ tử huyệt vừa công bố nên tôi mới giả vờ đau ốm để xin dừng buổi hỏi cung."),
            ("thủ đoạn dùng câu chữ mập mờ ('có thể', 'hình như', 'chắc là') để cài đường lui phản cung", ["mập mờ", "có thể", "hình như", "chắc là"],
             "Hình như hôm đó tôi cũng có bấm vào cái link đó hay sao ấy, có thể là tôi nhưng cũng không chắc lắm!",
             "Tôi cố tình dùng từ nước đôi để sau này ra Tòa nói là do tôi đoán mò, nhưng giờ tôi xin khẳng định dứt khoát...",
             "Tôi xin khẳng định chắc chắn 100% các hành vi trên là do chính tay tôi thực hiện."),
            ("việc bịa đặt ra một người đã chết hoặc người ở nước ngoài không rõ tung tích để đổ tội", ["đổ cho người đã chết", "người không rõ tung tích", "bịa tên người"],
             "Toàn bộ tài liệu này là của một người bạn cũ đã mất / đã vượt biên mất tích để lại cho tôi!",
             "Khi ĐTV đối chiếu thời점 tạo lập tệp tin trên máy tính là sau ngày người đó đi rất lâu, lời nói dối của tôi đã tự lộ tẩy...",
             "Tôi thừa nhận đã dựng chuyện đổ cho người vắng mặt để chạy tội, thực chất chính tôi là người tạo ra các tài liệu đó."),
            ("thái độ bắt bẻ câu chữ, đòi thay đổi Điều tra viên hoặc đòi dừng làm việc vô căn cứ", ["đòi đổi điều tra viên", "bắt bẻ", "gây khó dễ"],
             "Tôi thấy Điều tra viên hỏi gắt quá, tôi yêu cầu đổi Điều tra viên khác thì tôi mới làm việc!",
             "Tôi cố tình gây sự và đòi đổi ĐTV vì thấy cán bộ nắm quá chắc hồ sơ và tâm lý của tôi...",
             "Tôi hoàn toàn tôn trọng sự làm việc khách quan, đúng pháp luật của Điều tra viên và xin nghiêm túc trả lời."),
            ("chiêu trò khóc lóc ăn vạ nhưng không khai ra bất kỳ thông tin thực chất nào", ["khóc lóc", "ăn vạ", "kể khổ", "giả vờ hối hận"],
             "Hu hu tôi khổ quá cán bộ ơi, đời tôi thế là hết rồi, cán bộ thương tôi với... (nhưng hỏi đến đồng bọn thì im bặt)!",
             "Tôi hiểu nước mắt chỉ có giá trị khi đi kèm với sự thành khẩn khai báo ra sự thật và đồng phạm...",
             "Tôi xin bình tĩnh lại và khai báo chi tiết toàn bộ sự thật của vụ án bằng hành động thiết thực.")
        ],

        QA_25_CATEGORIES[6]: [
            ("kịch bản tiếp cận và dụ dỗ từng bước từ nhỏ đến lớn của đối tượng bên ngoài", ["dụ dỗ từng bước", "kịch bản lôi kéo", "tiếp cận như thế nào"],
             "Họ chỉ thuê tôi làm cộng tác viên dịch thuật / chạy quảng cáo bình thường rồi tự nhiên gửi tài liệu nhạy cảm vào!",
             "Ban đầu họ giao việc rất vô hại nhưng trả công hậu hĩnh, sau đó tăng dần mức độ nhạy cảm và trả tiền gấp đôi khiến tôi không dứt ra được...",
             "Tôi xin khai rõ từng bước trong kịch bản câu nhử, dụ dỗ của các đối tượng để làm rõ nguyên nhân tôi phạm tội."),
            ("lời hứa hẹn 'đảm bảo an toàn 100%, nếu có chuyện gì tổ chức sẽ lo lót hết' của kẻ chủ mưu", ["hứa bảo lãnh", "lo lót hết", "đảm bảo an toàn"],
             "Họ khẳng định với tôi là hệ thống của họ bảo mật tuyệt đối và có người lo lót hết rồi!",
             "Chỉ đến khi bị bắt giam và thấy chúng cắt đứt mọi liên lạc, tôi mới biết những lời hứa bảo vệ của chúng toàn là lừa đảo...",
             "Tôi đã nhận rõ bộ mặt thật của những kẻ cầm đầu dụ dỗ tôi và xin tố giác toàn bộ thông tin về chúng."),
            ("việc bị đối tượng xấu lợi dụng lúc bị can đang gặp biến cố gia đình hoặc khủng hoảng tài chính", ["lợi dụng biến cố", "lúc túng quẫn", "khủng hoảng"],
             "Không ai lợi dụng lúc tôi khó khăn cả!",
             "Đúng lúc tôi đang bế tắc nhất vì nợ nần và chuyện gia đình thì họ xuất hiện như 'ân nhân' cho vay tiền rồi ép tôi làm việc này để trừ nợ...",
             "Tôi xin trình bày rõ việc các đối tượng đã lợi dụng hoàn cảnh ngặt nghèo của tôi để lôi kéo tôi vào con đường phạm pháp."),
            ("thủ đoạn giữ giấy tờ tùy thân, hộ chiếu hoặc bắt ký giấy vay nợ khống để cưỡng ép", ["giữ giấy tờ", "ký nợ khống", "cưỡng ép", "bắt giữ người"],
             "Giấy tờ của tôi là do tôi làm mất chứ không ai thu giữ!",
             "Khi tôi sang đến nơi / nhận tiền xong, chúng thu ngay hộ chiếu và ép tôi điểm chỉ vào giấy nhận nợ 500 triệu đồng để khống chế...",
             "Chứng cứ EV01 và EV02 đã thu giữ đúng các giấy nhận nợ khống và hộ chiếu mà chúng dùng để cưỡng ép chúng tôi."),
            ("việc bị đe dọa tung hình ảnh, video nhạy cảm hoặc sai phạm quá khứ để bắt làm theo chỉ thị", ["tung ảnh nhạy cảm", "nắm điểm yếu", "tống tiền tinh thần"],
             "Tôi chẳng có điểm yếu hay hình ảnh gì sợ bị lộ cả!",
             "Chúng đã lén ghi hình buổi gặp mặt nhận tiền đầu tiên của tôi và dọa nếu tôi không làm tiếp vụ thứ hai thì sẽ gửi video đó về cơ quan tôi...",
             "Tôi xin khai rõ toàn bộ thủ đoạn khống chế, đe dọa tinh thần mà bọn chúng đã áp dụng đối với tôi."),
            ("việc bị kích động lòng tự ái, bất mãn xã hội qua các hội nhóm kín trên mạng", ["hội nhóm kín", "kích động bất mãn", "nhóm kín telegram"],
             "Tôi vào các nhóm đó chỉ để xem tin tức thời sự thôi!",
             "Trong nhóm kín đó, hàng ngày có hàng chục tài khoản ảo vào bơm thổi, kích động và xúi giục tôi phải hành động để 'thể hiện bản lĩnh'...",
             "Tôi xin cung cấp danh sách các nhóm kín và tài khoản quản trị viên đã trực tiếp kích động, xúi giục tôi."),
            ("sự phân hóa trách nhiệm giữa kẻ chủ mưu cầm đầu và người bị dụ dỗ, lôi kéo như bị can", ["phân hóa trách nhiệm", "người bị lôi kéo", "chính sách nhân đạo"],
             "Tôi không có tội gì để phải phân hóa!",
             "Nghe Điều tra viên giải thích rõ pháp luật luôn nghiêm trị kẻ chủ mưu nhưng khoan hồng cho người bị dụ dỗ biết ăn năn, tôi thấy nhẹ lòng hơn rất nhiều...",
             "Tôi xin thành khẩn khai báo toàn bộ để được hưởng chính sách phân hóa, khoan hồng dành cho người bị lôi kéo."),
            ("việc bị can đã trót nghe lời chúng để đi lôi kéo thêm những người nhẹ dạ khác", ["lôi kéo thêm người", "dụ người khác", "mở rộng mạng lưới"],
             "Tôi không lôi kéo bất kỳ ai khác!",
             "Vì chúng ép chỉ tiêu phải tìm thêm người phụ giúp tại địa phương nên tôi có nói dối để rủ thêm 02 người quen cùng làm...",
             "Tôi xin khai rõ danh tính những người mà tôi đã trót rủ rê để Cơ quan điều tra kịp thời xử lý và giải cứu họ.")
        ],

        QA_25_CATEGORIES[7]: [
            ("cấu hình, số sê-ri và nguồn gốc chiếc máy tính / điện thoại dùng làm công cụ gây án", ["số sê-ri", "máy tính gây án", "điện thoại gây án", "công cụ số"],
             "Đó là máy tính thông thường tôi mua cũ ngoài tiệm, bên trong có sẵn gì tôi không rõ!",
             "Chiếc máy trạm đó do chính tôi cài đặt hệ điều hành và thiết lập môi trường bảo mật riêng để phục vụ vụ việc này...",
             "Tôi xin xác nhận chiếc máy tính và điện thoại trong biên bản thu giữ EV01 chính là công cụ phạm tội của tôi."),
            ("cách thức thiết lập ổ đĩa mã hóa VeraCrypt/BitLocker và nơi giấu tệp khóa (Keyfile)", ["veracrypt", "bitlocker", "keyfile", "ổ đĩa mã hóa"],
             "Tôi không biết phân vùng ẩn VeraCrypt đó là của ai tạo ra trên máy!",
             "Tôi đã tạo phân vùng ẩn dung lượng 50GB bằng VeraCrypt và giấu tệp Keyfile dưới dạng một file nhạc MP3 trong thư mục hệ thống...",
             "Tôi xin chỉ rõ đường dẫn tệp Keyfile và đọc mật khẩu giải mã toàn bộ phân vùng ẩn VeraCrypt cho Cơ quan điều tra."),
            ("việc sử dụng phần cứng chuyên dụng, máy khắc laser, Box Phone Farm hoặc thiết bị nổ/vũ khí", ["box phone farm", "máy khắc laser", "thiết bị chuyên dụng", "vũ khí"],
             "Những thiết bị cơ khí / điện tử đó tôi mua về để nghiên cứu sửa chữa đồ gia dụng thôi!",
             "Toàn bộ số thiết bị chuyên dụng trong chứng cứ EV01, EV02 được tôi đặt mua linh kiện rời về tự lắp ráp theo bản vẽ của đầu mối...",
             "Tôi xin khai nhận toàn bộ quy trình mua sắm, lắp ráp và vận hành các thiết bị chuyên dụng để thực hiện tội phạm."),
            ("lịch sử các câu lệnh thực thi (Command History / Bash / PowerShell) còn lưu trong bộ nhớ máy", ["command history", "bash history", "powershell", "lịch sử lệnh"],
             "Mấy dòng lệnh kỹ thuật đó tôi copy trên mạng về chạy thử chứ không hiểu nó làm gì!",
             "Trước biên bản trích xuất lịch sử câu lệnh trùng khớp từng giây với thời điểm hệ thống mục tiêu bị tác động, tôi thừa nhận chính tôi đã gõ các lệnh đó...",
             "Tôi hoàn toàn thừa nhận toàn bộ các tập lệnh và kịch bản tự động trên máy là do tôi trực tiếp viết và thực thi."),
            ("việc sử dụng mạng riêng ảo VPN, Proxy dân cư hoặc mạng ẩn danh Tor để che giấu địa chỉ IP", ["vpn", "proxy", "mạng tor", "ẩn ip", "đổi ip"],
             "Tôi bật VPN chỉ để lướt web không bị giật lag thôi!",
             "Tôi đã mua gói VPN trả phí bằng tiền ảo và cấu hình chuỗi Proxy 3 lớp để che giấu địa chỉ IP thật mỗi khi đăng nhập...",
             "Tôi thừa nhận việc sử dụng VPN và Tor là thủ đoạn có chủ đích nhằm trốn tránh sự truy vết của Cơ quan An ninh điều tra."),
            ("thủ đoạn cài đặt chế độ tự động xóa dữ liệu (Auto-Wipe / Tin nhắn tự hủy) sau khi đọc", ["auto-wipe", "tự hủy", "xóa tự động", "đặt giờ xóa"],
             "Ứng dụng nó tự bật chế độ xóa tin nhắn chứ tôi không cài!",
             "Chính tôi đã bật chế độ tự hủy tin nhắn sau 5 phút trên Telegram/Signal và viết script xóa nhật ký máy mỗi khi tắt nguồn...",
             "Tôi xin khai rõ cơ chế tự hủy dữ liệu mà tôi đã cài đặt và giao nộp bản sao lưu trước khi xóa."),
            ("tài khoản quản trị (Admin/Root), Token phiên đăng nhập thu giữ nóng trên bộ nhớ RAM", ["session token", "admin", "root", "trích xuất ram"],
             "Tại sao máy của tôi lại đang mở sẵn tài khoản Admin đó thì tôi không giải thích được!",
             "Vì thiết bị C500-Forensic HID của Cơ quan điều tra đã đóng băng và trích xuất nóng bộ nhớ RAM ngay lúc máy tôi đang đăng nhập quyền Admin (EV01), tôi không thể chối cãi được nữa...",
             "Tôi công nhận phiên đăng nhập quyền Quản trị thu giữ trực tiếp trên RAM máy tính là của chính tôi."),
            ("việc giao nộp toàn bộ mật khẩu, mã PIN và khóa bảo mật 2 lớp (2FA Authenticator)", ["mã 2fa", "authenticator", "mã pin", "giao nộp mật khẩu"],
             "Ứng dụng tạo mã 2FA trên điện thoại bị khóa rồi, tôi không nhớ mã khôi phục!",
             "Mã khôi phục 2FA (Backup Codes) tôi có chụp ảnh lưu trong phần ghi chú bảo mật của điện thoại...",
             "Tôi xin tự nguyện mở khóa ứng dụng 2FA Authenticator và cung cấp đầy đủ mật khẩu để Cơ quan điều tra kiểm tra.")
        ],

        QA_25_CATEGORIES[8]: [
            ("phương thức liên lạc đơn tuyến và mật danh của đối tượng chỉ đạo từ nước ngoài", ["liên lạc đơn tuyến", "đối tượng nước ngoài", "mật danh chỉ đạo"],
             "Tôi không liên lạc với ai ở nước ngoài cả!",
             "Đối tượng ở nước ngoài dùng mật danh cố định, chỉ liên lạc với tôi qua kênh mã hóa và tuyệt đối cấm tôi hỏi thông tin cá nhân...",
             "Tôi xin khai toàn bộ mật danh, tài khoản, giọng nói đặc trưng và lịch sử chỉ đạo của đầu mối ở nước ngoài."),
            ("vai trò cụ thể của từng đối tượng đồng phạm trong nước đã bị bắt giữ hoặc đang lẩn trốn", ["vai trò đồng phạm", "ai làm khâu nào", "phân công trong nhóm"],
             "Tôi làm độc lập, không biết những người kia làm gì!",
             "Trong nhóm có sự phân công rõ: người lo kỹ thuật, người lo nhận tiền rửa tiền, người lo vận chuyển giao nhận...",
             "Tôi xin khai chi tiết sơ đồ phân công vai trò của từng đồng phạm đúng như chứng cứ EV04 và EV08."),
            ("địa điểm các cuộc họp bàn, giao nhận tiền hoặc giao nhận công cụ phạm tội giữa các đồng phạm", ["họp bàn", "giao nhận tiền", "giao nhận hàng", "gặp đồng bọn"],
             "Tôi chưa từng đi họp bàn hay giao nhận gì với ai!",
             "Chúng tôi đã gặp nhau chớp nhoáng tại hầm đỗ xe và quán nước ven đường để giao nhận thiết bị và tiền mặt như camera an ninh đã ghi lại...",
             "Tôi xin xác nhận toàn bộ các địa điểm và thời gian gặp gỡ đồng phạm để bàn bạc và giao nhận tang vật."),
            ("việc sử dụng mật khẩu khẩu lệnh hoặc ký hiệu nhận biết khi gặp mặt giao nhận trực tiếp", ["khẩu lệnh", "mật khẩu gặp mặt", "ký hiệu nhận biết", "ám hiệu giao hàng"],
             "Làm gì có khẩu lệnh hay ám hiệu như phim trinh thám thế cán bộ!",
             "Khi đến điểm hẹn, người giao hàng phải đọc đúng mã số tờ tiền mệnh giá nhỏ đã chụp ảnh gửi trước qua Telegram thì mới giao gói hàng...",
             "Tôi xin khai rõ toàn bộ hệ thống ám hiệu, khẩu lệnh dùng để nhận diện đồng bọn khi giao dịch trực tiếp."),
            ("mâu thuẫn quyền lợi, tiền bạc giữa bị can với các đồng phạm khác trong đường dây", ["mâu thuẫn đồng bọn", "tranh ăn", "nghi ngờ nhau"],
             "Tôi không quen biết họ nên không có mâu thuẫn gì!",
             "Thời gian gần đây giữa tôi và đầu mối có xảy ra cãi vã gay gắt vì họ ăn chặn tiền công và đẩy phần việc nguy hiểm nhất cho tôi...",
             "Chính vì thấy rõ sự bất công và lừa lọc của đồng bọn, tôi xin thành khẩn khai báo toàn bộ để vạch mặt chúng."),
            ("kịch bản thống nhất lời khai ('hợp đồng im lặng') giữa các đồng phạm trước khi bị bắt", ["thống nhất lời khai", "hợp đồng im lặng", "dặn nhau chối tội"],
             "Không ai dặn tôi phải khai thế nào cả!",
             "Họ đã gửi cho tôi một bản tài liệu hướng dẫn 'Kịch bản trả lời khi bị Công an triệu tập' và dặn phải xóa sạch tin nhắn mỗi tối...",
             "Tài liệu hướng dẫn đối phó thu giữ trong chứng cứ EV04 chính là kịch bản mà kẻ cầm đầu đã發 cho chúng tôi học thuộc."),
            ("việc nhận dạng qua ảnh các đối tượng trong đường dây do Cơ quan điều tra đưa ra", ["nhận dạng qua ảnh", "bản ảnh nhận dạng", "nhìn ảnh nhận diện"],
             "Nhìn mấy tấm ảnh này tôi thấy lạ hoắc, không nhận ra ai cả!",
             "Trong bản ảnh gồm 06 người mà Điều tra viên đưa ra, tôi nhận ra người ở ảnh số 2 và số 5 chính là người đã trực tiếp giao nhận với tôi...",
             "Tôi xin ký xác nhận vào Biên bản nhận dạng đối với các đối tượng đồng phạm mà tôi đã chỉ ra."),
            ("thông tin về nơi ẩn náu hiện tại hoặc phương án trốn chạy của đồng phạm chưa bị bắt", ["nơi ẩn náu", "đang trốn ở đâu", "phương án bỏ trốn"],
             "Họ trốn đi đâu làm sao tôi biết được!",
             "Tôi từng nghe đối tượng đó nói nếu có biến sẽ trốn về một căn nhà thuê sẵn ở vùng giáp biên giới để chờ vượt biên...",
             "Tôi xin cung cấp ngay địa chỉ căn nhà thuê bí mật và số điện thoại dự phòng của tên đồng phạm đang lẩn trốn để Công an truy bắt.")
        ],

        QA_25_CATEGORIES[9]: [
            (f"giá trị chứng minh của vật chứng [EV01] ({ev_list[0][1] if len(ev_list)>0 else ''})", ["ev01", "vật chứng 01", "chứng cứ đầu tiên"],
             "Tôi vẫn nghi ngờ quy trình thu giữ chứng cứ EV01 đó!",
             "Chứng cứ EV01 được thu giữ quả tang và niêm phong có chữ ký của chính tôi, tôi biết không thể phủ nhận...",
             f"Tôi hoàn toàn tâm phục khẩu phục và thừa nhận vật chứng [EV01] ({ev_list[0][1] if len(ev_list)>0 else ''})."),
            (f"kết luận giám định chuyên môn tại vật chứng [EV02] ({ev_list[1][1] if len(ev_list)>1 else ''})", ["ev02", "vật chứng 02", "giám định ev02"],
             "Kết luận giám định EV02 đó có thể chưa khách quan!",
             "Trước kết luận giám định khoa học và pháp lý tại EV02 của cơ quan chuyên môn, tôi xin rút lại ý kiến phản đối...",
             f"Tôi công nhận 100% tính chính xác của Kết luận giám định tại chứng cứ [EV02]."),
            (f"sơ đồ truy vết dòng tiền tại vật chứng [EV03] ({ev_list[2][1] if len(ev_list)>2 else ''})", ["ev03", "vật chứng 03", "dòng tiền ev03"],
             "Số tiền trong EV03 là giao dịch dân sự bình thường!",
             "Dòng tiền trong EV03 đã chỉ rõ nguồn tiền chuyển từ ví của tổ chức phạm tội thẳng về tài khoản của tôi...",
             f"Tôi xin thừa nhận toàn bộ dòng tiền phạm tội được chứng minh tại vật chứng [EV03]."),
            (f"tài liệu trinh sát và lời khai đồng phạm tại vật chứng [EV04] ({ev_list[3][1] if len(ev_list)>3 else ''})", ["ev04", "vật chứng 04"],
             "Chứng cứ EV04 chỉ là lời khai một phía!",
             "Nội dung EV04 khớp hoàn toàn với dữ liệu máy tính và sao kê ngân hàng của tôi...",
             f"Tôi xin thừa nhận toàn bộ nội dung trong vật chứng [EV04] là đúng sự thật."),
            (f"dữ liệu định vị BTS [EV05] và dữ liệu khôi phục ổ cứng [EV06]", ["ev05", "ev06", "bts ev05", "khôi phục ev06"],
             "Sao điện thoại và ổ cứng đã xóa của tôi lại còn lưu những thứ đó được!",
             "Chứng cứ EV05 và EV06 đã bóc trần hoàn toàn lời khai gian dối về lịch trình và các tệp tin tôi đã xóa...",
             "Tôi xin công nhận toàn bộ dữ liệu định vị BTS [EV05] và các tệp khôi phục [EV06]."),
            (f"sao kê chi tiêu [EV07] và biên bản nhận dạng/đối chất [EV08]", ["ev07", "ev08", "nhận dạng ev08"],
             "Tôi không có ý kiến gì thêm về EV07 và EV08...",
             "Cả chứng cứ tài chính EV07 và nhân chứng nhận dạng EV08 đều đã khóa chặt hành vi của tôi...",
             "Tôi hoàn toàn thừa nhận tính hợp pháp và sự thật tại vật chứng [EV07] và [EV08]."),
            (f"giám định kỹ thuật hình sự [EV09] và băng ghi hình/IP gốc [EV10]", ["ev09", "ev10", "ip gốc ev10", "sinh trắc học ev09"],
             "Trước băng ghi hình và giám định vân tay/sinh trắc học này thì tôi im lặng...",
             "Vật chứng EV09 và EV10 là bằng chứng khoa học đanh thép cuối cùng khiến tôi biết mọi sự chối cãi đều vô nghĩa...",
             "Trước trọn bộ 10 vật chứng từ EV01 đến EV10, tôi xin cúi đầu nhận tội toàn diện."),
            ("nhận thức về chính sách khoan hồng tại Điều 51 và khoản 3 chương An ninh quốc gia BLHS", ["khoan hồng điều 51", "giảm nhẹ hình phạt", "chính sách nhân đạo"],
             "Tôi chưa nghĩ đến chuyện xin khoan hồng!",
             "Tôi hiểu rằng chỉ khi thành khẩn khai báo, ăn năn hối cải và tố giác đồng phạm thì tôi mới được áp dụng các tình tiết giảm nhẹ này...",
             "Tôi xin thành khẩn khai báo toàn bộ sự thật và lập công chuộc tội để được hưởng sự khoan hồng của pháp luật.")
        ],

        # --- CHỦ ĐỀ 11 -> 25: 15 CHỦ ĐỀ TỪ KHÓA THỰC CHIẾN MỞ RỘNG (+3.000 CÂU) ---
        QA_25_CATEGORIES[10]: [  # TỪ KHÓA: THỜI GIAN / KHI NÀO / MẤY GIỜ
            ("THỜI GIAN chính xác (vào KHI NÀO, ngày tháng năm nào, lúc MẤY GIỜ) bị can bắt đầu tham gia vụ việc", ["thời gian", "khi nào", "mấy giờ", "ngày nào", "bắt đầu lúc nào"],
             "Tôi không nhớ rõ là bắt đầu từ KHI NÀO, hình như cách đây mấy tháng vào buổi tối nhưng MẤY GIỜ thì chịu!",
             "Tôi bắt đầu liên lạc và nhận việc từ khoảng đầu quý trước, thường thao tác vào khung giờ 23h30 đến 01h30 đêm...",
             "Tôi xin khai chính xác THỜI GIAN: Tôi bắt đầu nhận chỉ đạo từ ngày 10 tháng trước, thực hiện vào lúc 23 giờ 15 phút đúng như nhật ký máy."),
            ("vào KHI NÀO và lúc MẤY GIỜ bị can thực hiện hành vi trọng tâm nhất của vụ án", ["lúc mấy giờ", "thời điểm gây án", "khi nào thực hiện", "giờ nào"],
             "Hôm đó cả ngày tôi bận trăm công nghìn việc, làm sao nhớ được lúc MẤY GIỜ mình làm gì!",
             "Dữ liệu nhật ký hệ thống ghi nhận lúc 01h45 rạng sáng, đúng là THỜI GIAN đó tôi đang mở máy thực hiện...",
             "Tôi xác nhận THỜI GIAN thực hiện hành vi phạm tội là từ 01h15 đến 02h30 sáng như dữ liệu Timestamp SHA-256 đã ghi nhận."),
            ("khoảng THỜI GIAN kéo dài BAO LÂU kể từ lúc chuẩn bị công cụ cho đến khi hoàn tất hành vi", ["bao lâu", "kéo dài bao lâu", "mất bao nhiêu thời gian", "trong bao lâu"],
             "Mọi việc diễn ra tình cờ trong chốc lát thôi chứ không có chuẩn bị lâu dài!",
             "Quá trình chuẩn bị thiết bị và thử nghiệm kéo dài khoảng hơn 3 tuần lễ trước khi thực hiện chính thức...",
             "Tôi xin khai rõ toàn bộ mốc THỜI GIAN chuẩn bị là 25 ngày và thời gian thực hiện trực tiếp là 14 giờ liên tục."),
            ("KHI NÀO là lần cuối cùng bị can liên lạc hoặc nhận tiền từ đối tượng chỉ đạo trước khi bị bắt", ["lần cuối khi nào", "liên lạc lần cuối", "nhận tiền lúc nào"],
             "Tôi cắt liên lạc lâu lắm rồi, không nhớ lần cuối là KHI NÀO!",
             "Lần cuối cùng tôi nhắn tin và nhận tiền là cách thời điểm bị bắt đúng 48 tiếng đồng hồ...",
             "Tôi xin khai chính xác lần liên lạc cuối cùng là lúc 21 giờ 30 phút tối cách đây 2 ngày."),
            ("vào khung THỜI GIAN nào trong ngày các đối tượng thường hẹn nhau họp trực tuyến", ["khung giờ nào", "họp lúc mấy giờ", "thời gian hẹn"],
             "Chúng tôi không có giờ giấc hẹn cố định nào cả!",
             "Do lệch múi giờ với đầu mối nước ngoài nên chúng tôi luôn cố định khung THỜI GIAN họp là 22h00 tối thứ Tư và Chủ nhật...",
             "Tôi xin khai rõ lịch trình và khung giờ họp định kỳ của toàn bộ đường dây."),
            ("mốc THỜI GIAN bị can xóa dữ liệu và tiêu hủy tang vật là lúc MẤY GIỜ", ["xóa lúc mấy giờ", "tiêu hủy khi nào", "thời điểm xóa"],
             "Tôi dọn máy tính ngẫu nhiên chứ không nhớ xóa lúc MẤY GIỜ!",
             "Ngay khi nghe tin đồng bọn bị động lúc 18h chiều hôm đó, đến 18h15 là tôi lập tức bấm xóa dữ liệu...",
             "Tôi thừa nhận đã cố tình xóa dữ liệu vào lúc 18 giờ 15 phút trước khi lực lượng chức năng ập vào."),
            ("sự trùng khớp từng phút giữa THỜI GIAN trên sao kê nhận tiền với THỜI GIAN gửi dữ liệu phạm tội", ["trùng khớp thời gian", "cùng thời điểm", "khớp giờ"],
             "Việc hai mốc THỜI GIAN đó gần nhau chỉ là sự trùng hợp ngẫu nhiên thôi!",
             "Cứ đúng 15 phút sau khi tôi gửi kết quả xong là ví USDT của tôi nổ tiền, tôi biết không thể gọi là trùng hợp được...",
             "Sự trùng khớp tuyệt đối về THỜI GIAN giữa giao dịch nhận tiền và hành vi phạm tội là bằng chứng chính xác 100%."),
            ("tại sao lời khai về THỜI GIAN của bị can lại lệch hoàn toàn so với giờ ghi trên camera và trạm BTS", ["lệch thời gian", "sai giờ", "mâu thuẫn thời gian"],
             "Chắc đồng hồ của camera hoặc trạm thu sóng bị chạy sai giờ đấy!",
             "Đồng hồ hệ thống viễn thông quốc gia và camera đồng bộ chuẩn từng giây, tôi biết mình đã khai gian mốc THỜI GIAN...",
             "Tôi xin nhận đã cố tình khai lệch THỜI GIAN 2 tiếng đồng hồ để tạo chứng cứ ngoại phạm giả.")
        ],

        QA_25_CATEGORIES[11]: [  # TỪ KHÓA: VỢ / CHỒNG / CON CÁI
            ("VỢ và CON của bị can ở nhà có biết nguồn tiền bị can mang về là tiền phạm tội không", ["vợ", "con", "vợ con", "vợ biết không", "đưa cho vợ"],
             "VỢ và CON tôi ở nhà chỉ biết tôi đi làm lương thiện, tuyệt đối đừng lôi VỢ CON tôi vào!",
             "Khi tôi đưa khoản tiền lớn về, VỢ tôi có gặng hỏi nguồn gốc nhưng tôi gắt lên bảo vợ cứ cầm lo cho CON ăn học...",
             "Tôi xin cam đoan VỢ và các CON tôi hoàn toàn không biết nguồn tiền đó là do tôi phạm tội mà có."),
            ("bị can có mấy người CON, các CON đang học ở đâu và ai sẽ chăm sóc CON khi bị can chấp hành án", ["mấy người con", "con học ở đâu", "ai nuôi con", "thương con"],
             "Chuyện CON CÁI của tôi để gia đình tôi tự thu xếp!",
             "Tôi có 2 đứa CON còn nhỏ đang tuổi đi học... Nghĩ đến cảnh một mình VỢ phải gồng gánh nuôi CON khi tôi đi tù, tôi xót xa lắm...",
             "Vì tương lai của các CON và thương VỢ tảo tần, tôi xin thành khẩn khai báo toàn bộ để sớm được hưởng khoan hồng trở về."),
            ("việc bị can mượn điện thoại, SIM hoặc tài khoản ngân hàng đứng tên VỢ để nhận tiền", ["tài khoản của vợ", "điện thoại của vợ", "đứng tên vợ", "nhờ vợ nhận tiền"],
             "Tài khoản của VỢ tôi là do cô ấy tự quản lý chi tiêu chợ búa, tôi không động vào!",
             "Có 02 lần tài khoản của tôi bị hạn mức nên tôi đã lấy điện thoại của VỢ lúc vợ đang nấu cơm để nhận khoản tiền chuyển về rồi rút ra ngay...",
             "Tôi xin nhận trách nhiệm đã tự ý dùng tài khoản ngân hàng của VỢ để nhận tiền mà VỢ tôi hoàn toàn không hay biết."),
            ("tài sản (nhà đất, sổ tiết kiệm, xe cộ) mới mua đứng tên VỢ hoặc CON lấy tiền từ đâu", ["đất đứng tên vợ", "sổ tiết kiệm của vợ", "mua xe cho vợ"],
             "Đó là tiền của bên nhà ngoại cho VỢ tôi chứ không phải tiền của tôi!",
             "Thực chất số tiền mua tài sản đứng tên VỢ tôi được trích từ khoản tiền thù lao USDT mà tôi quy đổi ra tiền mặt tháng trước...",
             "Tôi xin khai rõ phần tài sản đứng tên VỢ được mua từ nguồn tiền thu lợi bất chính và xin vận động VỢ tự nguyện giao nộp."),
            ("lần cuối bị can nói chuyện với VỢ CON trước khi bị bắt giữ, bị can đã dặn dò VỢ điều gì", ["dặn vợ điều gì", "nói gì với vợ", "gọi cho vợ"],
             "Tôi chỉ dặn VỢ ở nhà giữ gìn sức khỏe và trông CON thôi!",
             "Lúc linh cảm sắp bị bắt, tôi có gọi bảo VỢ cất kỹ chiếc cặp da trong tủ nhưng chưa kịp nói bên trong có gì thì công an đến...",
             "Tôi xin khai thật những lời tôi đã dặn VỢ trước khi bị bắt để Cơ quan điều tra thu giữ đúng chiếc cặp tài liệu đó."),
            ("thái độ của VỢ bị can khi khuyên bị can chấm dứt giao du với các đối tượng bất minh", ["vợ khuyên", "vợ can ngăn", "cãi nhau với vợ"],
             "VỢ chồng tôi chẳng bao giờ cãi nhau chuyện bạn bè của tôi cả!",
             "VỢ tôi từng khóc và dọa ly hôn nếu tôi còn thức đêm khóa trái cửa phòng làm việc với đám người trên mạng...",
             "Giá như tôi nghe lời khuyên can của VỢ ngay từ đầu thì gia đình tôi đã không rơi vào bi kịch hôm nay."),
            ("việc các đối tượng cầm đầu gửi hình ảnh trường học của CON bị can để đe dọa, ép buộc", ["dọa con", "trường học của con", "bắt cóc con", "an toàn của con"],
             "Không ai dám động đến CON của tôi cả!",
             "Chúng gửi đúng tấm ảnh chụp CON tôi lúc tan học cổng trường kèm lời nhắn 'Làm nốt việc này nếu muốn con mày bình an'...",
             "Chính vì bị chúng lấy sự an toàn của VỢ CON ra uy hiếp nên tôi mới hoảng loạn làm theo; nay tôi xin tố giác toàn bộ về chúng."),
            ("bức thư hoặc lời nhắn bị can muốn gửi cho VỢ CON sau khi thành khẩn nhận tội hôm nay", ["viết thư cho vợ", "nhắn cho vợ con", "xin lỗi vợ con"],
             "Lúc này tôi chưa muốn nhắn gì cả.",
             "Tôi muốn xin lỗi VỢ CON vì sự ích kỷ và tham lam của mình, và mong VỢ ở nhà hợp tác nộp lại số tiền kia giúp tôi...",
             "Tôi xin viết bản tự khai thành khẩn và viết thư nhắn VỢ mang toàn bộ số tiền thu lợi bất chính đến nộp cho Cơ quan An ninh điều tra.")
        ],

        QA_25_CATEGORIES[12]: [  # TỪ KHÓA: BAO NHIÊU NGƯỜI / MẤY NGƯỜI
            ("tổng cộng có BAO NHIÊU NGƯỜI (MẤY NGƯỜI) tham gia trong đường dây/nhóm của bị can", ["bao nhiêu người", "mấy người", "tổng cộng mấy người", "có bao nhiêu đối tượng"],
             "Chỉ có đúng 1 mình tôi thôi, làm gì có BAO NHIÊU NGƯỜI nào khác!",
             "Theo những gì tôi biết trong nhóm kín và các lần giao dịch thì nhóm nội địa có khoảng 5 đến 6 người...",
             "Tôi xin khai chính xác: Đường dây này có tổng cộng 08 người (gồm 02 đối tượng chỉ đạo ở nước ngoài và 06 người ở trong nước)."),
            ("trong lần trực tiếp thực hiện hành vi tại hiện trường hôm đó, bị can đi cùng BAO NHIÊU NGƯỜI", ["đi mấy người", "có mấy người đi cùng", "hiện trường có bao nhiêu người"],
             "Hôm đó tôi đi một mình một xe chứ không đi cùng ai hết!",
             "Camera ghi hình có bóng người thứ hai đứng cảnh giới ngoài cổng... Đúng là hôm đó chúng tôi đi 02 người...",
             "Tôi xin khai rõ: Hôm đó có 03 người trực tiếp có mặt tại hiện trường, tôi là người thao tác chính còn 02 người kia cảnh giới và vận chuyển."),
            ("bị can đã trực tiếp dụ dỗ, lôi kéo hoặc chuyển tiền cho BAO NHIÊU NGƯỜI khác", ["lôi kéo bao nhiêu người", "chuyển tiền cho mấy người", "tuyển mấy người"],
             "Tôi không lôi kéo hay chuyển tiền cho ai cả!",
             "Tôi đã chuyển tiền công và hướng dẫn cho 03 người khác ở các tỉnh lân cận cùng tham gia...",
             "Tôi xin cung cấp danh sách đầy đủ họ tên, số tài khoản của những người mà tôi đã trực tiếp lôi kéo và chi trả tiền."),
            ("có BAO NHIÊU NGƯỜI biết mật khẩu máy chủ / kho dữ liệu mật của nhóm bị can", ["mấy người biết mật khẩu", "ai giữ mật khẩu", "bao nhiêu người có quyền truy cập"],
             "Mật khẩu máy của tôi thì chỉ một mình tôi biết thôi!",
             "Tài khoản quản trị kho dữ liệu chung đó chỉ có đúng 03 người cốt cán được cấp quyền truy cập...",
             "Tôi xin khai rõ 03 người nắm giữ khóa giải mã và quyền quản trị hệ thống của đường dây."),
            ("trong cuộc họp kín bàn kế hoạch trước khi gây án có BAO NHIÊU NGƯỜI tham dự", ["cuộc họp có mấy người", "bao nhiêu người họp", "ai tham dự cuộc họp"],
             "Tôi không tham gia cuộc họp kín nào cả!",
             "Trong phòng họp trực tuyến mã hóa đêm hôm đó có hiển thị 07 tài khoản tham gia bàn kế hoạch...",
             "Tôi xin khai rõ danh tính và biệt danh của toàn bộ 07 đối tượng có mặt trong cuộc họp giao nhiệm vụ."),
            ("đối tượng cầm đầu ở nước ngoài điều hành cùng lúc BAO NHIÊU NGƯỜI tại Việt Nam", ["điều hành bao nhiêu người", "mấy chân rết", "bao nhiêu nhánh"],
             "Họ điều hành ai ở đâu làm sao tôi biết được!",
             "Qua bảng phân công kinh phí bị lộ một lần trong nhóm, tôi thấy họ chia làm 03 nhánh với khoảng hơn chục người ở nội địa...",
             "Tôi xin khai toàn bộ thông tin về các nhánh và số lượng đối tượng trong mạng lưới mà tôi nắm được."),
            ("số tiền phạm tội sau khi thu về được chia cho BAO NHIÊU NGƯỜI hưởng lợi", ["chia cho mấy người", "bao nhiêu người nhận tiền", "mấy người ăn chia"],
             "Tôi không chia tiền với ai hết!",
             "Mỗi khoản tiền về đều phải chia làm 04 phần theo tỷ lệ đã cam kết từ trước...",
             "Tôi xin khai rõ 04 đối tượng cùng tham gia ăn chia số tiền thu lợi bất chính trong vụ án này."),
            ("hiện còn BAO NHIÊU NGƯỜI trong nhóm của bị can đang ở ngoài vòng pháp luật chưa bị bắt", ["còn mấy người chưa bị bắt", "bao nhiêu người đang trốn"],
             "Ai bị bắt hay chưa bị bắt tôi hoàn toàn không biết!",
             "Ngoài những người đã bị bắt cùng đợt với tôi, hiện vẫn còn 02 đối tượng phụ trách kỹ thuật và giao nhận đang lẩn trốn...",
             "Tôi xin cung cấp ngay thông tin nhận dạng và nơi ở của 02 đối tượng đồng phạm còn lại để Cơ quan điều tra bắt giữ.")
        ],

        QA_25_CATEGORIES[13]: [  # TỪ KHÓA: PHẠM TỘI VỚI AI / CÙNG AI / VỚI AI
            ("bị can đã bàn bạc và thực hiện hành vi PHẠM TỘI VỚI AI trong suốt quá trình vừa qua", ["phạm tội với ai", "làm với ai", "cùng ai", "bàn bạc với ai"],
             "Tôi không PHẠM TỘI VỚI AI cả, mọi việc chỉ có một mình tôi biết!",
             "Tôi đã bàn bạc và phối hợp trực tiếp với đối tượng có biệt danh trong chứng cứ EV02 và một người quen ở nội địa...",
             f"Tôi xin thành khẩn khai báo toàn bộ những người đã cùng tôi bàn bạc và thực hiện hành vi '{short_article}'."),
            ("ai là người khởi xướng, ai là người chuẩn bị công cụ và bị can làm CÙNG AI ở khâu cuối cùng", ["ai khởi xướng", "làm cùng ai", "phối hợp với ai"],
             "Không có ai khởi xướng hay phối hợp với tôi hết!",
             "Đầu mối bên ngoài là người khởi xướng và cấp tiền, còn ở trong nước tôi làm cùng với một đối tượng phụ trách vận chuyển/kỹ thuật...",
             "Tôi xin khai rõ sự phân công giữa kẻ khởi xướng, người cung cấp công cụ và người trực tiếp thực hành cùng tôi."),
            ("trước khi thực hiện hành vi, bị can đã gặp gỡ trực tiếp hoặc gọi điện trao đổi VỚI AI", ["gặp ai", "gọi điện cho ai", "trao đổi với ai", "nhắn tin với ai"],
             "Tôi chỉ gọi điện cho người thân và khách hàng bình thường thôi!",
             "Nhật ký cuộc gọi và định vị BTS cho thấy trước giờ gây án 2 tiếng tôi có gặp và gọi cho đối tượng đồng phạm...",
             "Tôi thừa nhận trước khi gây án đã trực tiếp liên lạc và thống nhất kế hoạch với đồng phạm như nhật ký điện thoại đã ghi lại."),
            ("sau khi thực hiện xong hành vi, bị can đã báo cáo kết quả và gửi dữ liệu/tang vật CHO AI", ["báo cáo cho ai", "gửi cho ai", "giao cho ai", "ai nhận"],
             "Tôi làm xong thì để trong máy tôi chứ không gửi hay báo cáo CHO AI cả!",
             "Ngay sau khi hoàn thành, tôi phải chụp ảnh màn hình / đóng gói tang vật gửi ngay cho tài khoản của người chỉ đạo để nghiệm thu nhận tiền...",
             "Tôi xin khai rõ tài khoản nhận dữ liệu và địa điểm giao nhận tang vật sau khi thực hiện xong tội phạm."),
            ("trong số những người làm cùng, bị can thân tín nhất VỚI AI và hay tâm sự kế hoạch VỚI AI", ["thân nhất với ai", "tin tưởng ai", "tâm sự với ai"],
             "Trên mạng ảo ai tin ai mà thân tín hả cán bộ!",
             "Trong nhóm tôi có liên lạc gần gũi nhất với một người cùng quê cũng bị lôi kéo vào đường dây này...",
             "Tôi xin khai rõ mối quan hệ cụ thể giữa tôi và từng thành viên trong đường dây."),
            ("ai là người đã đứng ra bảo lãnh hoặc giới thiệu bị can vào làm việc VỚI nhóm đối tượng này", ["ai giới thiệu", "ai bảo lãnh", "ai dẫn dắt"],
             "Tôi tự tìm hiểu trên mạng chứ không có ai giới thiệu hay bảo lãnh cả!",
             "Chính một người quen cũ đã đứng ra giới thiệu và bảo lãnh độ tin cậy thì đầu mối bên kia mới giao việc và chuyển tiền cho tôi...",
             "Tôi xin khai rõ họ tên, lai lịch của người đã đóng vai trò trung gian giới thiệu tôi vào đường dây."),
            ("bị can đã dùng tài khoản ngân hàng chung hoặc ví tiền ảo chung VỚI AI", ["dùng chung ví với ai", "chung tài khoản với ai", "ai giữ khóa chung"],
             "Ví tiền và tài khoản của tôi là cá nhân độc lập, không chung đụng VỚI AI!",
             "Chiếc ví lạnh đa chữ ký (Multi-sig) đó cần có sự xác nhận của cả tôi và đối tượng quản lý tài chính của nhóm thì mới rút được tiền...",
             "Tôi xin khai rõ cơ chế quản lý tài chính chung và danh tính người đồng sở hữu ví tiền phạm tội với tôi."),
            ("nếu bây giờ cho đối chất trực tiếp, bị can có dám khẳng định mình đã làm việc đó CÙNG AI không", ["đối chất với ai", "chỉ mặt ai", "nhận diện đồng phạm"],
             "Tôi không có gì để đối chất với ai cả!",
             "Nếu được đối chất trực tiếp theo Điều 189 BLTTHS, tôi sẵn sàng chỉ rõ từng người đã bàn bạc và giao tiền cho tôi...",
             "Tôi hoàn toàn sẵn sàng tham gia đối chất để giúp Cơ quan An ninh điều tra làm rõ vai trò của toàn bộ đồng phạm.")
        ],

        QA_25_CATEGORIES[14]: [  # TỪ KHÓA: Ở ĐÂU / ĐỊA ĐIỂM NÀO / CHỖ NÀO
            ("bị can đã thực hiện hành vi phạm tội Ở ĐÂU (tại ĐỊA ĐIỂM NÀO, phòng nào, khu vực nào)", ["ở đâu", "địa điểm nào", "chỗ nào", "tại đâu", "hiện trường ở đâu"],
             "Tôi chỉ ngồi ở quán cà phê công cộng đông người thôi chứ không có địa điểm bí mật nào cả!",
             "Tôi đã thuê một phòng trọ khép kín / ngồi tại phòng làm việc riêng khóa trái cửa để thực hiện nhằm tránh bị phát hiện...",
             "Tôi xin khai chính xác ĐỊA ĐIỂM thực hiện hành vi phạm tội đúng như sơ đồ hiện trường và định vị BTS tại chứng cứ EV05."),
            ("các công cụ, thiết bị phạm tội và tài liệu mật hiện còn lại đang được bị can cất giấu Ở ĐÂU", ["giấu ở đâu", "cất ở đâu", "để ở chỗ nào", "nơi cất giấu"],
             "Công an khám nhà thu hết rồi, tôi còn giấu cái gì Ở ĐÂU nữa đâu!",
             "Ngoài những thứ ở bàn làm việc, tôi còn cất một túi tài liệu và ổ cứng dự phòng dưới đáy thùng hàng trong nhà kho...",
             "Tôi xin chỉ dẫn chính xác vị trí cất giấu toàn bộ tang vật và dữ liệu còn lại để Cơ quan điều tra thu giữ."),
            ("bị can và các đối tượng đồng phạm thường hẹn gặp nhau Ở ĐÂU để bàn bạc hoặc giao nhận tiền", ["hẹn gặp ở đâu", "gặp nhau chỗ nào", "nhà nghỉ nào", "quán nào"],
             "Chúng tôi không bao giờ gặp nhau ngoài đời nên không có địa điểm hẹn!",
             "Mỗi lần cần giao nhận trực tiếp, chúng tôi thường chọn hầm đỗ xe trung tâm thương mại hoặc quán ăn ven đô không có camera...",
             "Tôi xin khai chi tiết toàn bộ các ĐỊA ĐIỂM hẹn gặp bí mật giữa tôi và các đối tượng trong đường dây."),
            ("máy chủ (Server/VPS) và hệ thống điều khiển của đường dây đang được đặt Ở ĐÂU", ["máy chủ đặt ở đâu", "server ở đâu", "vps nước nào"],
             "Máy chủ trên mạng đám mây thì biết nó nằm Ở ĐÂU mà khai!",
             "Theo thông số kỹ thuật lúc tôi đăng nhập cấu hình thì cụm máy chủ chính đặt tại trung tâm dữ liệu ở nước ngoài (Singapore / Hồng Kông / châu Âu)...",
             "Tôi xin cung cấp toàn bộ địa chỉ IP, nhà cung cấp dịch vụ và vị trí đặt máy chủ điều khiển của đường dây."),
            ("số tiền mặt rút ra từ ngân hàng / sàn tiền ảo đã được bị can đem đi tiêu thụ hoặc cất giữ Ở ĐÂU", ["tiền để ở đâu", "rút tiền ở đâu", "cây atm nào", "két sắt ở đâu"],
             "Tôi rút tiền tiêu vặt dọc đường, làm sao nhớ rút ở cây ATM nào hay để Ở ĐÂU!",
             "Tôi thường đeo khẩu trang đi rút tiền mặt tại các cây ATM khác quận vào buổi tối, sau đó đem về cất trong két sắt và gửi ở quê...",
             "Tôi xin khai rõ các địa điểm rút tiền mặt và nơi đang cất giữ số tiền thu lợi bất chính còn lại."),
            ("khi vượt biên / vận chuyển hàng cấm / trinh sát mục tiêu, bị can đã đi qua những ĐỊA ĐIỂM NÀO", ["đi qua đâu", "tuyến đường nào", "cửa khẩu nào", "đường mòn nào"],
             "Tôi chỉ đi du lịch thăm người quen theo đường chính ngạch thôi!",
             "Dữ liệu định vị vệ tinh Garmin / BTS trong chứng cứ EV01, EV05 đã vẽ lại toàn bộ lộ trình tôi đi qua đường tiểu ngạch biên giới...",
             "Tôi xin khai nhận toàn bộ lộ trình di chuyển và các ĐỊA ĐIỂM tập kết trên tuyến biên giới / mục tiêu trọng điểm."),
            ("bị can mua các thiết bị phần cứng, phôi giấy tờ giả, vũ khí hoặc hóa chất đó Ở ĐÂU", ["mua ở đâu", "nguồn hàng ở đâu", "lấy ở đâu ra"],
             "Tôi nhặt được hoặc mua trôi nổi ngoài chợ trời chứ không nhớ cửa hàng nào!",
             "Tôi đặt mua qua một hội nhóm chuyên cung cấp đồ ngầm trên mạng, sau đó họ gửi xe khách / chuyển phát nhanh về điểm nhận hàng ở ngoại thành...",
             "Tôi xin khai rõ nguồn cung cấp, địa điểm kho hàng và phương thức vận chuyển toàn bộ công cụ phạm tội."),
            ("nếu không bị bắt giữ kịp thời, bị can dự định sẽ trốn đi Ở ĐÂU", ["định trốn đi đâu", "trốn ở đâu", "nơi lẩn trốn"],
             "Tôi sống đàng hoàng tại nhà chứ việc gì phải trốn đi Ở ĐÂU!",
             "Tôi đã chuẩn bị sẵn tiền mặt và giấy tờ để nếu thấy động sẽ di chuyển ngay vào các tỉnh phía Nam hoặc tìm đường vượt biên...",
             "Tôi thừa nhận đã có kế hoạch chuẩn bị nơi lẩn trốn nhưng đã bị Cơ quan An ninh điều tra kịp thời ngăn chặn.")
        ],

        QA_25_CATEGORIES[15]: [  # TỪ KHÓA: NHƯ THẾ NÀO / BẰNG CÁCH NÀO / THỦ ĐOẠN
            ("bị can đã thực hiện hành vi vi phạm đó NHƯ THẾ NÀO (BẰNG CÁCH NÀO, quy trình từng bước ra sao)", ["như thế nào", "bằng cách nào", "làm thế nào", "quy trình", "thủ đoạn"],
             "Tôi chỉ làm vài thao tác đơn giản theo hướng dẫn có sẵn chứ không biết quy trình phức tạp NHƯ THẾ NÀO!",
             "Đầu tiên tôi nhận yêu cầu và công cụ qua kênh mã hóa, sau đó tiến hành thu thập/chế tạo/tấn công theo 3 bước rồi gửi báo cáo nghiệm thu...",
             f"Tôi xin trình bày chi tiết từng bước phương thức, thủ đoạn thực hiện hành vi [{profile_text}] từ lúc bắt đầu đến khi kết thúc."),
            ("bị can đã vượt qua hệ thống bảo mật, tường lửa hoặc sự kiểm soát của cơ quan chức năng BẰNG CÁCH NÀO", ["vượt qua bảo mật", "qua mắt bằng cách nào", "vượt tường lửa"],
             "Hệ thống tự mở sẵn chứ tôi không dùng thủ đoạn vượt tường lửa hay qua mắt ai cả!",
             "Tôi đã lợi dụng tài khoản nội bộ kết hợp công cụ rà quét lỗ hổng / giấy tờ ngụy tạo để vượt qua các chốt kiểm soát...",
             "Tôi xin khai rõ lỗ hổng bảo mật và thủ đoạn kỹ thuật mà tôi đã lợi dụng để xâm nhập / qua mắt sự kiểm soát."),
            ("các đối tượng đã chuyển tiền và công cụ phạm tội từ nước ngoài về cho bị can NHƯ THẾ NÀO", ["chuyển về như thế nào", "nhận hàng bằng cách nào", "gửi đồ thế nào"],
             "Họ gửi bưu phẩm thương mại thông thường thôi!",
             "Họ tháo rời thiết bị giấu trong kiện hàng điện tử gia dụng gửi qua đường tiểu ngạch, còn tiền thì chuyển qua chuỗi ví USDT trộn tiền (Mixer)...",
             "Tôi xin khai chi tiết phương thức ngụy trang vận chuyển công cụ và quy trình chuyển tiền ngầm xuyên biên giới."),
            ("bị can đã kiểm tra, xác thực độ tin cậy với đối tượng chỉ đạo BẰNG CÁCH NÀO khi chưa từng gặp mặt", ["xác thực bằng cách nào", "tin nhau thế nào", "kiểm tra thế nào"],
             "Thấy người ta nói chuyện hợp ý trên mạng thì tin thôi!",
             "Chúng tôi xác thực bằng khóa chữ ký số PGP và một khoản tiền thử thách ban đầu, đúng mật mã thì mới nhận nhiệm vụ...",
             "Tôi xin khai rõ quy trình xác thực mật mã và kiểm tra chéo giữa các mắt xích trong tổ chức."),
            ("bị can đã ngụy trang, che giấu hành vi phạm tội trước mặt đồng nghiệp và gia đình NHƯ THẾ NÀO", ["ngụy trang thế nào", "che giấu bằng cách nào", "giấu vợ thế nào"],
             "Tôi làm việc minh bạch nên không cần phải ngụy trang che giấu ai!",
             "Ban ngày tôi vẫn làm việc chuyên môn bình thường, còn trên máy tính tôi tạo màn hình Desktop ảo để hễ có người bước vào là chuyển cảnh ngay...",
             "Tôi thừa nhận toàn bộ các thủ đoạn tạo vỏ bọc ngụy trang nhằm che giấu hành vi phạm tội trong thời gian dài."),
            ("việc cắt ghép, chỉnh sửa tài liệu hoặc chế tạo tang vật được thực hiện kỹ thuật NHƯ THẾ NÀO", ["chỉnh sửa thế nào", "cắt ghép bằng cách nào", "chế tạo thế nào"],
             "Tôi không có kỹ năng cắt ghép hay chế tạo tinh vi như vậy!",
             "Dữ liệu dự án gốc trên ổ cứng NVMe (EV03) đã lưu lại toàn bộ các lớp (Layer) chỉnh sửa và công thức chế tạo của tôi...",
             "Tôi xin thực nghiệm lại toàn bộ thao tác kỹ thuật để chứng minh quá trình tôi trực tiếp làm ra các vật phẩm vi phạm đó."),
            ("khi phát hiện có dấu hiệu bị lộ, bị can đã xử lý và thông báo cho đồng bọn BẰNG CÁCH NÀO", ["báo động bằng cách nào", "xử lý khi bị lộ", "tín hiệu khẩn cấp"],
             "Tôi không phát tín hiệu báo động nào cho ai cả!",
             "Theo quy ước, khi có biến tôi chỉ cần gửi một ký tự đặc biệt vào nhóm chat là toàn bộ các đầu mối khác sẽ tự động xóa tài khoản...",
             "Tôi xin khai rõ quy ước báo động khẩn cấp và cách thức tiêu hủy dấu vết của nhóm."),
            ("bị can đánh giá NHƯ THẾ NÀO về việc mọi thủ đoạn tinh vi của mình đều đã bị Cơ quan An ninh điều tra bóc gỡ", ["đánh giá thế nào", "bị bóc gỡ", "tâm phục khẩu phục"],
             "Đó là do tôi không may mắn thôi!",
             "Thực sự tôi từng rất tự tin vào trình độ công nghệ và vỏ bọc của mình, không ngờ Cơ quan An ninh điều tra lại thu thập chứng cứ bài bản và chính xác đến vậy...",
             "Tôi hoàn toàn tâm phục khẩu phục trước nghiệp vụ của Cơ quan An ninh điều tra và xin thành khẩn nhận tội.")
        ],

        QA_25_CATEGORIES[16]: [  # TỪ KHÓA: BAO NHIÊU TIỀN / MẤY TỶ / CHIA CHÁC
            ("chính xác là BAO NHIÊU TIỀN (mấy trăm triệu, mấy tỷ hay bao nhiêu USD/USDT) bị can đã nhận tổng cộng", ["bao nhiêu tiền", "mấy tỷ", "mấy trăm triệu", "bao nhiêu đô", "tổng tiền"],
             "Tôi chỉ nhận vài triệu bạc tiền công lặt vặt thôi chứ làm gì đến mấy trăm triệu hay mấy tỷ!",
             "Khi đối chiếu tổng hợp cả tiền mặt, tiền chuyển khoản và số dư ví USDT tại chứng cứ EV03, EV07 thì tổng số tiền đúng là rất lớn...",
             f"Tôi xin khai chính xác tổng số tiền thu lợi bất chính trong vụ '{short_article}' đúng từng đồng như bảng sao kê giám định tài chính."),
            ("mỗi một lần thực hiện trót lọt (mỗi video / mỗi tài liệu / mỗi chuyến hàng), bị can được trả BAO NHIÊU TIỀN", ["mỗi lần bao nhiêu tiền", "đơn giá bao nhiêu", "trả công mỗi vụ"],
             "Họ cho tùy tâm lúc vài trăm nghìn lúc vài triệu chứ không có mức giá cố định!",
             "Họ định giá rất rõ: tài liệu/nhiệm vụ thông thường là 1.000 - 2.000 USD, còn nhiệm vụ trọng điểm thì từ 5.000 - 10.000 USD...",
             "Tôi xin khai rõ biểu giá trả thưởng và số tiền cụ thể tôi đã nhận cho từng lần thực hiện hành vi phạm tội."),
            ("trong tổng số tiền phạm tội, bị can giữ lại BAO NHIÊU TIỀN và chuyển tiếp cho đồng phạm BAO NHIÊU TIỀN", ["giữ lại bao nhiêu", "chuyển đi bao nhiêu", "chia bao nhiêu tiền"],
             "Tôi không giữ tiền cũng không chuyển tiền cho đồng phạm nào cả!",
             "Tôi được hưởng 30% tổng số tiền chuyển về, còn 70% tôi phải chia cho khâu vận chuyển và chuyển trả về ví tổng...",
             "Tôi xin kê khai chi tiết số tiền tôi thực hưởng và số tiền đã chuyển cho từng đồng phạm trong đường dây."),
            ("hiện tại trong két sắt, tài khoản ngân hàng và ví lạnh của bị can còn lại BAO NHIÊU TIỀN", ["còn lại bao nhiêu tiền", "trong ví còn bao nhiêu", "két sắt có bao nhiêu"],
             "Tôi tiêu hết sạch rồi, hiện tại trong người tôi không còn đồng nào cả!",
             "Số tiền tôi tiêu xài cá nhân khoảng 30%, hiện vẫn còn khoảng 70% nằm trong ví lạnh Ledger và tài khoản gửi người thân...",
             "Tôi xin khai chính xác số tiền còn lại và tự nguyện ký ủy quyền để Cơ quan điều tra thu hồi toàn bộ vào ngân sách."),
            ("bị can đã chi BAO NHIÊU TIỀN để mua sắm thiết bị, thuê máy chủ VPS và mua tài khoản rác phục vụ phạm tội", ["chi phí mua thiết bị", "thuê vps hết bao nhiêu", "vốn bỏ ra"],
             "Tôi dùng đồ có sẵn chứ không bỏ tiền ra đầu tư công cụ phạm tội!",
             "Đầu mối bên kia đã cấp trước cho tôi một khoản kinh phí khoảng 5.000 USDT để mua sắm thiết bị chuyên dụng và thuê hạ tầng mạng...",
             "Tôi xin khai rõ khoản kinh phí hoạt động do tổ chức cấp và các hóa đơn mua sắm công cụ phạm tội."),
            ("nếu vụ việc lần này không bị phát hiện, các đối tượng hứa sẽ trả thêm cho bị can BAO NHIÊU TIỀN nữa", ["hứa trả thêm bao nhiêu", "tiền thưởng hứa hẹn"],
             "Không có lời hứa thưởng tiền nào thêm cả!",
             "Chúng hứa nếu hoàn thành xong giai đoạn cuối này sẽ chuyển khoản thưởng đặc biệt gấp 3 lần số tiền trước đó...",
             "Tôi thừa nhận vì mờ mắt trước khoản tiền thưởng lớn mà chúng hứa hẹn nên đã bất chấp hậu quả để thực hiện."),
            ("tại sao với mức lương chính thức của mình, bị can lại có BAO NHIÊU TIỀN để tiêu xài xa hoa và trả nợ nhanh như vậy", ["tiêu xài xa hoa", "tiền đâu trả nợ", "bất minh tài sản"],
             "Tôi trúng thưởng trò chơi trên mạng và được họ hàng cho tiền trả nợ đấy!",
             "Trước sao kê EV07 chứng minh các khoản thanh toán nợ và mua sắm đều xuất phát từ tiền bán USDT ngay sau ngày gây án, tôi xin nhận...",
             "Tôi thừa nhận toàn bộ số tiền trả nợ và chi tiêu lớn trong thời gian qua đều là tiền thu lợi bất chính từ vụ án."),
            ("bị can có biết việc tự nguyện nộp lại số tiền bất chính sẽ ảnh hưởng thế nào đến khung hình phạt không", ["nộp tiền giảm án", "khắc phục tiền bạc"],
             "Tôi chưa rõ quy định đó!",
             "Tôi hiểu theo điểm b khoản 1 Điều 51 BLHS, nếu tự nguyện khắc phục hậu quả và nộp lại toàn bộ tiền thu lợi bất chính sẽ là tình tiết giảm nhẹ rất quan trọng...",
             "Tôi xin cam kết nộp lại 100% số tiền thu lợi bất chính ngay trong giai đoạn điều tra để xin hưởng lượng khoan hồng.")
        ],

        QA_25_CATEGORIES[17]: [  # TỪ KHÓA: BỐ MẸ / ANH EM / HỌ HÀNG / QUÊ QUÁN
            ("BỐ MẸ đẻ và ANH CHỊ EM ruột của bị can ở quê hiện làm gì, có biết việc bị can làm không", ["bố mẹ", "bố", "mẹ", "anh trai", "chị gái", "em trai", "ở quê"],
             "BỐ MẸ tôi ở quê già yếu làm nông/nghỉ hưu rồi, xin cán bộ đừng làm phiền đến BỐ MẸ tôi!",
             "BỐ MẸ tôi cả đời tần tảo nuôi tôi ăn học, cứ ngỡ tôi trên thành phố làm ăn đàng hoàng, nào ngờ tôi lại đi vào con đường này...",
             "Tôi xin khai rõ về BỐ MẸ và ANH CHỊ EM ruột. Gia đình ở quê hoàn toàn không biết hành vi phạm tội của tôi."),
            ("việc bị can nhờ ANH EM, EM RỂ hoặc HỌ HÀNG đứng tên hộ tài sản, đất đai, tài khoản ngân hàng", ["em rể", "anh em đứng tên", "họ hàng đứng tên", "nhờ đứng tên đất"],
             "Tài sản của ANH EM, HỌ HÀNG tôi là tiền của họ tự mua chứ không phải đứng tên hộ tôi!",
             "Vì sợ để tên mình sẽ lộ tài sản bất minh nên tôi có nhờ người EM RỂ và anh họ đứng tên giúp trên hợp đồng chuyển nhượng đất (EV03)...",
             "Tôi xin khai thật toàn bộ các tài sản và tài khoản ngân hàng tôi đã nhờ ANH EM, HỌ HÀNG đứng tên hộ để che giấu."),
            ("những lần bị can về QUÊ thăm BỐ MẸ kết hợp mang theo tài liệu hoặc tiền mặt về cất giấu", ["về quê", "mang tiền về quê", "giấu ở nhà bố mẹ"],
             "Tôi về QUÊ chỉ để thăm BỐ MẸ dịp lễ Tết thôi chứ không mang theo đồ đạc gì!",
             "Trong chuyến về QUÊ tháng trước, tôi có gửi BỐ MẸ giữ hộ một cuốn sổ tiết kiệm và để một chiếc hộp khóa trong buồng cũ...",
             "Tôi xin thành khẩn khai báo số tài sản và thiết bị tôi đã đem về gửi tại nhà BỐ MẸ ở quê."),
            ("truyền thống cách mạng của gia đình, BỐ MẸ và nỗi ân hận khi phản bội lại truyền thống đó", ["truyền thống cách mạng", "gia đình có công", "phản bội truyền thống"],
             "Tôi không muốn nhắc đến chuyện truyền thống gia đình lúc này!",
             "BỐ MẸ và ông bà tôi đều là những người có công, chấp hành nghiêm chỉnh chủ trương của Đảng và Nhà nước; tôi thực sự không còn mặt mũi nào nhìn BỐ MẸ...",
             "Nghĩ đến công ơn sinh thành của BỐ MẸ và truyền thống gia đình, tôi vô cùng ăn năn hối cải và xin khai báo toàn bộ sự thật."),
            ("việc bị can lợi dụng uy tín hoặc mối quan hệ của BỐ MẸ, HỌ HÀNG để tạo vỏ bọc", ["lợi dụng uy tín gia đình", "mượn danh nghĩa người thân"],
             "Tôi tự làm tự chịu, không mượn danh nghĩa của BỐ MẸ hay HỌ HÀNG bao giờ!",
             "Đôi lúc tôi có đem chuyện gia đình, họ hàng ra nói để tạo lòng tin với đối tác và che mắt mọi người xung quanh...",
             "Tôi xin nhận lỗi vì đã lợi dụng uy tín của gia đình làm bình phong cho hành vi vi phạm pháp luật của bản thân."),
            ("có người ANH EM hay HỌ HÀNG nào ở nước ngoài đã móc nối với bị can trong vụ án này không", ["họ hàng ở nước ngoài", "anh em Việt kiều", "người thân ở nước ngoài"],
             "Tôi không có HỌ HÀNG nào ở nước ngoài liên quan đến chuyện này!",
             "Có một người họ hàng xa định cư ở nước ngoài đã kết nối tôi với đối tượng cầm đầu trong một lần gọi điện hỏi thăm...",
             "Tôi xin khai rõ vai trò kết nối ban đầu của người quen ở nước ngoài dẫn đến việc tôi tham gia đường dây."),
            ("sức khỏe của BỐ MẸ già hiện nay và mong muốn sớm cải tạo trở về phụng dưỡng BỐ MẸ", ["bố mẹ già", "phụng dưỡng bố mẹ", "bố mẹ ốm"],
             "BỐ MẸ tôi ở nhà đã có anh chị em khác chăm sóc rồi.",
             "MẸ tôi ở quê đang bệnh nặng, nếu biết tôi bị mức án cao chắc bà không qua khỏi... Cán bộ cho tôi cơ hội lập công để giảm án về với MẸ tôi!",
             "Vì chữ hiếu với BỐ MẸ già, tôi xin thành khẩn nhận tội và tích cực hợp tác điều tra để sớm có ngày trở về."),
            ("lời khuyên của BỐ MẸ khi thấy bị can tiêu tiền bất thường hoặc giao du với người lạ", ["bố mẹ khuyên", "lời dặn của bố mẹ"],
             "BỐ MẸ tôi ở xa nên không biết công việc hàng ngày của tôi.",
             "Mỗi lần gọi điện BỐ tôi đều dặn 'Làm gì cũng phải giữ mình, đừng tham đồng tiền bất chính', vậy mà tôi đã làm trái lời BỐ...",
             "Tôi vô cùng hối hận vì đã không nghe lời răn dạy của BỐ MẸ.")
        ],

        QA_25_CATEGORIES[18]: [  # TỪ KHÓA: NGƯỜI YÊU / BỒ / QUAN HỆ BÍ MẬT
            ("mối quan hệ với NGƯỜI YÊU / bạn gái / nhân tình bí mật và việc chi tiêu tiền phạm tội cho người này", ["người yêu", "bạn gái", "bạn trai", "bồ", "nhân tình", "quan hệ tình cảm"],
             "Đó là chuyện tình cảm riêng tư của tôi, cô ấy không biết gì về công việc của tôi cả!",
             "Tôi có quen một NGƯỜI YÊU bên ngoài và thường xuyên chuyển tiền, mua quà đắt tiền cho cô ấy từ nguồn tiền nhận được trong vụ án...",
             "Tôi xin khai rõ danh tính NGƯỜI YÊU và những khoản tiền, tài sản tôi đã chuyển cho cô ấy giữ hộ."),
            ("việc bị can thường xuyên ở tại căn hộ / nhà trọ của NGƯỜI YÊU để lẩn tránh và thao tác trên mạng", ["ở nhà người yêu", "căn hộ của bồ", "trốn ở nhà bạn gái"],
             "Tôi chỉ sang chơi bình thường chứ không mang công việc sang nhà NGƯỜI YÊU làm!",
             "Vì sợ làm ở nhà chính sẽ bị vợ và hàng xóm để ý, tôi đã đặt một bộ máy tính phụ tại căn hộ của NGƯỜI YÊU để liên lạc với đường dây...",
             "Tôi xin khai rõ địa chỉ căn hộ của NGƯỜI YÊU nơi tôi cất giấu chiếc laptop thứ hai và các tệp tài liệu mật."),
            ("việc đối tượng nước ngoài sử dụng 'mỹ nhân kế' / tình cảm yêu đương giả tạo để câu nhử bị can", ["mỹ nhân kế", "bẫy tình", "lừa tình cảm", "quen qua mạng"],
             "Tôi là người tỉnh táo, làm gì có chuyện sập bẫy tình cảm của ai!",
             "Ban đầu một tài khoản nữ rất xinh đẹp chủ động làm quen, tâm sự tình cảm với tôi suốt nhiều tháng rồi mới nhờ tôi thu thập tài liệu giúp...",
             "Tôi thừa nhận đã bị rơi vào bẫy tình cảm (Honey-trap) và bị khống chế bằng các cuộc gọi video nhạy cảm."),
            ("các chuyến đi du lịch nước ngoài / nghỉ dưỡng sang trọng cùng NGƯỜI YÊU bằng tiền tài trợ của tổ chức", ["du lịch cùng người yêu", "nghỉ dưỡng", "tiền đi du lịch"],
             "Tiền đi du lịch là chúng tôi tự góp tiền cá nhân đi thôi!",
             "Thực chất chuyến đi du lịch nước ngoài đó là do tổ chức bên kia đài thọ toàn bộ chi phí để tôi kết hợp gặp mặt nhận chỉ thị...",
             "Tôi xin khai rõ lịch trình chuyến đi du lịch trá hình để nhận nhiệm vụ và kinh phí từ đầu mối nước ngoài."),
            ("NGƯỜI YÊU của bị can có trực tiếp đi rút tiền mặt hoặc gửi bưu kiện giúp bị can không", ["nhờ người yêu rút tiền", "bạn gái gửi hàng"],
             "Cô ấy không bao giờ đi rút tiền hay gửi đồ gì cho tôi cả!",
             "Có 02 lần tôi bận nên đã đưa thẻ ATM và gói hàng bọc kín nhờ NGƯỜI YÊU đi rút tiền và gửi chuyển phát nhanh giúp, nhưng cô ấy không biết bên trong là gì...",
             "Tôi xin khai trung thực những lần tôi nhờ bạn gái đi giao dịch hộ để Cơ quan điều tra làm rõ."),
            ("mâu thuẫn tình cảm hoặc áp lực phải chu cấp tiền bạc cho NGƯỜI YÊU/nhân tình dẫn đến phạm tội", ["chu cấp cho bồ", "áp lực tiền tình", "bao nuôi"],
             "Tôi không có áp lực chu cấp tiền bạc cho ai hết!",
             "Vì muốn có nhiều tiền để chu cấp cho mối quan hệ ngoài luồng và giữ thể diện nên tôi mới làm liều nhận tiền của bọn chúng...",
             "Tôi thừa nhận lối sống buông thả và nhu cầu tiền bạc cho mối quan hệ cá nhân đã đẩy tôi vào con đường phạm tội."),
            ("điện thoại và SIM liên lạc riêng chỉ dùng giữa bị can và NGƯỜI YÊU có lưu dữ liệu vụ án không", ["điện thoại riêng với người yêu", "icloud chung"],
             "Điện thoại đó chỉ có ảnh chụp kỷ niệm cá nhân thôi!",
             "Trong tài khoản iCloud / Google Drive dùng chung trên chiếc máy đó có đồng bộ một số ảnh chụp màn hình giao dịch tiền ảo của tôi...",
             "Tôi xin cung cấp tài khoản đám mây trên chiếc điện thoại phụ đó để Cơ quan điều tra trích xuất dữ liệu."),
            ("thái độ của bị can khi NGƯỜI YÊU đã làm việc với Cơ quan điều tra và giao nộp các vật phẩm bị can gửi giữ", ["người yêu đã giao nộp", "bạn gái đã khai"],
             "Cô ấy giao nộp cái gì cơ? Tôi không gửi gì cho cô ấy cả!",
             "Nếu cô ấy đã tự nguyện mang chiếc túi tôi gửi đến giao nộp cho Cơ quan An ninh điều tra rồi thì tôi không còn gì để giấu nữa...",
             "Tôi xin xác nhận toàn bộ số đồ vật và tiền mặt mà bạn gái tôi đã giao nộp chính là tang vật của vụ án do tôi gửi giữ.")
        ],

        QA_25_CATEGORIES[19]: [  # TỪ KHÓA: BẠN BÈ / ĐỒNG NGHIỆP / CẤP TRÊN
            ("trong số BẠN BÈ, ĐỒNG NGHIỆP và CẤP TRÊN, có ai biết hoặc tiếp tay cho hành vi của bị can không", ["bạn bè", "đồng nghiệp", "cấp trên", "sếp", "bạn thân"],
             "BẠN BÈ và ĐỒNG NGHIỆP của tôi không ai biết chuyện này cả!",
             "Đa số ĐỒNG NGHIỆP không biết, nhưng có một người BẠN BÈ thân ngoài xã hội đã giới thiệu chỗ mua thiết bị/tài khoản cho tôi...",
             "Tôi xin khai rõ ai trong số BẠN BÈ, ĐỒNG NGHIỆP hoàn toàn không liên quan và ai đã giúp sức cho tôi."),
            ("việc bị can mượn tài khoản truy cập hoặc chữ ký số của ĐỒNG NGHIỆP / CẤP TRÊN để thực hiện hành vi", ["mượn tài khoản đồng nghiệp", "chữ ký số của sếp", "máy tính đồng nghiệp"],
             "Ai giữ tài khoản người nấy, tôi không bao giờ dùng tài khoản của ĐỒNG NGHIỆP hay CẤP TRÊN!",
             "Lợi dụng lúc ĐỒNG NGHIỆP đi ra ngoài không khóa màn hình máy tính và biết mật khẩu của họ, tôi đã lén cắm USB vào sao chép dữ liệu...",
             "Tôi thừa nhận đã lén lút sử dụng máy tính và quyền truy cập của ĐỒNG NGHIỆP để lấy dữ liệu mà họ không hay biết."),
            ("những buổi nhậu nhẹt, tụ tập BẠN BÈ mà tại đó bị can đã thu thập thông tin hoặc phát tán tài liệu", ["nhậu nhẹt", "tụ tập bạn bè", "khoe khoang với bạn"],
             "Đi ăn uống với BẠN BÈ thì chỉ nói chuyện vui vẻ đời thường thôi!",
             "Trong các buổi ngồi với BẠN BÈ làm ở các ngành liên quan, tôi đã cố tình gợi chuyện để dò hỏi thông tin nội bộ rồi ghi âm lại...",
             "Tôi xin khai rõ những lần lợi dụng các buổi gặp gỡ BẠN BÈ, ĐỒNG NGHIỆP để thu thập tin tức trái phép."),
            ("vai trò của CẤP TRÊN trực tiếp: CẤP TRÊN có chỉ đạo ngầm hay bị can đã qua mặt CẤP TRÊN", ["cấp trên chỉ đạo", "qua mặt cấp trên", "báo cáo sếp"],
             "Mọi việc tôi đều làm theo quy trình báo cáo CẤP TRÊN đàng hoàng!",
             "Thực chất tôi đã làm giả số liệu báo cáo để qua mặt CẤP TRÊN, hoặc lợi dụng sự tin tưởng của CẤP TRÊN để trình ký kẹp tài liệu sai phạm...",
             "Tôi xin khai trung thực về trách nhiệm của cá nhân tôi và làm rõ việc tôi đã qua mặt CẤP TRÊN như thế nào."),
            ("việc vay mượn tiền hoặc nhờ BẠN BÈ đứng ra nhận bưu kiện, chuyển tiền hộ", ["nhờ bạn nhận hàng", "nhờ bạn chuyển tiền", "vay tiền bạn"],
             "Tôi không nhờ BẠN BÈ nào nhận đồ hay chuyển tiền hộ cả!",
             "Tôi có nhờ một người BẠN học cũ nhận hộ kiện hàng gửi từ biên giới về và nói dối bạn đó là phụ tùng máy móc...",
             "Tôi xin khai rõ họ tên, địa chỉ người BẠN đã vô tình nhận bưu kiện giúp tôi để Cơ quan điều tra xác minh."),
            ("những lời cảnh báo của BẠN BÈ, ĐỒNG NGHIỆP khi thấy bị can có quan hệ phức tạp", ["bạn bè cảnh báo", "đồng nghiệp nhắc nhở"],
             "Không ai cảnh báo gì tôi hết!",
             "Một số ĐỒNG NGHIỆP có nhắc tôi phải cẩn thận với các đối tác nước ngoài không rõ lai lịch, nhưng vì hám lợi nên tôi phớt lờ...",
             "Tôi rất hối hận vì đã bỏ qua lời cảnh báo chân thành của BẠN BÈ và ĐỒNG NGHIỆP."),
            ("việc bị can định lôi kéo thêm BẠN BÈ hoặc CẤP DƯỚI vào đường dây để hưởng hoa hồng", ["lôi kéo đồng nghiệp", "rủ bạn bè", "ép cấp dưới"],
             "Tôi không rủ rê BẠN BÈ hay ép CẤP DƯỚI nào cả!",
             "Tôi từng thăm dò ý kiến 02 người BẠN và 01 CẤP DƯỚI để định kéo họ vào làm cùng, may mà họ từ chối...",
             "Tôi xin khai rõ những người mà tôi đã tiếp cận để định lôi kéo vào đường dây."),
            ("đối chiếu lời khai của ĐỒNG NGHIỆP và BẠN BÈ đã làm chứng trong hồ sơ vụ án (EV04, EV08)", ["lời khai đồng nghiệp", "nhân chứng bạn bè"],
             "Chắc họ hiểu lầm hoặc nhớ nhầm về tôi thôi!",
             "Những gì ĐỒNG NGHIỆP và BẠN BÈ tôi khai trong biên bản nhân chứng là hoàn toàn khách quan, đúng với những gì đã diễn ra...",
             "Tôi hoàn toàn công nhận lời khai của các nhân chứng là ĐỒNG NGHIỆP và BẠN BÈ của tôi trong hồ sơ.")
        ],

        QA_25_CATEGORIES[20]: [  # TỪ KHÓA: NGOẠI PHẠM / KHÔNG CÓ MẶT / LỊCH TRÌNH GIẢ
            ("chứng cứ NGOẠI PHẠM mà bị can đưa ra (khai rằng lúc đó đang ở nhà / đi tỉnh khác / KHÔNG CÓ MẶT)", ["ngoại phạm", "không có mặt", "ở nhà ngủ", "đi vắng", "chứng cứ ngoại phạm"],
             "Giờ đó tôi đang ở nhà ngủ say / đang đi công tác tỉnh khác, tôi có chứng cứ NGOẠI PHẠM rõ ràng, sao tôi gây án được!",
             "Tôi đã cố tình để chiếc điện thoại chính ở nhà cắm sạc để tạo định vị NGOẠI PHẠM giả, còn bản thân tôi mang điện thoại phụ đi gây án...",
             "Tôi xin thú nhận chứng cứ NGOẠI PHẠM tôi khai ban đầu là hoàn toàn ngụy tạo nhằm đánh lạc hướng Cơ quan điều tra."),
            ("tại sao bị can khai KHÔNG CÓ MẶT tại hiện trường nhưng camera AI và trạm BTS (EV05, EV10) lại ghi nhận chính xác bị can", ["camera quay được", "bts ghi nhận", "có mặt tại hiện trường"],
             "Camera nhìn nhầm người có dáng giống tôi thôi, tôi khẳng định tôi KHÔNG CÓ MẶT ở đó!",
             "Trước hình ảnh trích xuất độ phân giải cao từ camera nhận diện khuôn mặt AI (EV04, EV10) và tọa độ GPS/BTS (EV05), tôi không thể chối việc có mặt được nữa...",
             "Tôi xin thừa nhận chính tôi đã trực tiếp có mặt tại hiện trường vào đúng thời điểm đó."),
            ("thủ đoạn nhờ người khác chấm công hộ, cầm điện thoại hộ hoặc đặt vé tàu xe giả để tạo lịch trình NGOẠI PHẠM", ["chấm công hộ", "đặt vé giả", "lịch trình giả", "tạo ngoại phạm"],
             "Tôi tự đi làm và tự đi lại chứ không nhờ ai tạo lịch trình giả!",
             "Đúng là hôm đó tôi đã nhờ người quen quẹt thẻ chấm công hộ và mua vé xe khứ hồi nhưng không đi để tạo bằng chứng NGOẠI PHẠM...",
             "Tôi xin khai rõ toàn bộ kế hoạch dựng chứng cứ NGOẠI PHẠM giả mà tôi đã chuẩn bị từ trước."),
            ("nếu lúc đó bị can KHÔNG CÓ MẶT và không mở máy, tại sao tài khoản của bị can lại đăng nhập bằng vân tay/khuôn mặt", ["đăng nhập vân tay", "faceid", "ai mở máy"],
             "Tôi không giải thích được tại sao hệ thống lại báo xác thực sinh trắc học của tôi!",
             "Hệ thống bảo mật yêu cầu quét khuôn mặt / vân tay trực tiếp mới mở được khóa, nên chỉ có chính tôi ngồi trước máy mới thực hiện được...",
             "Tôi thừa nhận không có bất kỳ ai khác, chính tôi là người đã mở khóa sinh trắc học và thực hiện hành vi."),
            ("sự mâu thuẫn giữa lời khai NGOẠI PHẠM của bị can với lời khai của người nhà và nhân chứng", ["mâu thuẫn ngoại phạm", "người nhà bác bỏ"],
             "Người nhà tôi nhớ nhầm ngày giờ đấy!",
             "Khi biết chính người nhà cũng đã xác nhận đêm hôm đó tôi đi ra ngoài đến gần sáng mới về, chứng cứ NGOẠI PHẠM của tôi đã sụp đổ hoàn toàn...",
             "Tôi xin rút lại lời khai gian dối về việc ở nhà và xin khai đúng lịch trình di chuyển thực tế."),
            ("tại sao trên tang vật thu giữ tại nơi bị can bảo 'chưa từng đặt chân tới' lại có dấu vân tay và ADN của bị can (EV09)", ["chưa từng đến", "vân tay tại hiện trường", "adn trên tang vật"],
             "Làm sao vân tay của tôi lại có ở đó được, chắc có sự nhầm lẫn!",
             "Kết luận giám định dấu vết đường vân và ADN tại chứng cứ EV09 là khoa học tuyệt đối, tôi thừa nhận mình đã trực tiếp cầm nắm tang vật tại đó...",
             "Trước kết quả giám định vân tay và ADN trên tang vật, tôi xin nhận đã trực tiếp có mặt và thực hiện hành vi."),
            ("việc bị can điều khiển từ xa (Remote Desktop / TeamViewer / Botnet C2) để tạo vỏ bọc KHÔNG CÓ MẶT tại chỗ", ["điều khiển từ xa", "remote", "không có mặt trực tiếp"],
             "Tôi không biết điều khiển từ xa là gì cả!",
             "Tôi nghĩ rằng mình ngồi ở quán cà phê cách đó 20km dùng Remote Desktop điều khiển về máy trạm thì sẽ có bằng chứng NGOẠI PHẠM...",
             "Tôi thừa nhận đã sử dụng công cụ điều khiển từ xa và hẹn giờ tự động để tạo vỏ bọc NGOẠI PHẠM."),
            ("bị can còn giữ bất kỳ lý lẽ NGOẠI PHẠM giả tạo nào nữa không trước khi ký biên bản hôm nay", ["bỏ ngoại phạm giả", "hết lý lẽ chối"],
             "Tôi đang suy nghĩ lại xem còn chi tiết nào chưa khớp...",
             "Toàn bộ kịch bản NGOẠI PHẠM tôi chuẩn bị đều đã bị Điều tra viên dùng chứng cứ kỹ thuật bóc trần từng điểm một...",
             "Tôi xin từ bỏ hoàn toàn kịch bản NGOẠI PHẠM giả tạo và thành khẩn khai nhận toàn bộ sự thật.")
        ],

        QA_25_CATEGORIES[21]: [  # TỪ KHÓA: ĐIỆN THOẠI / ZALO / TELEGRAM / TIN NHẮN / SIM RÁC
            ("bị can sử dụng mấy chiếc ĐIỆN THOẠI, mấy số SIM và những ứng dụng nhắn tin nào (ZALO, TELEGRAM, SIGNAL)", ["điện thoại", "zalo", "telegram", "signal", "sim rác", "mấy số điện thoại"],
             "Tôi chỉ dùng đúng 01 chiếc ĐIỆN THOẠI và 01 số SIM chính chủ đăng ký ZALO liên lạc gia đình thôi!",
             "Ngoài máy chính, tôi có giấu 01 chiếc ĐIỆN THOẠI phụ lắp SIM rác không chính chủ chỉ chuyên dùng để vào TELEGRAM và SIGNAL liên lạc với nhóm...",
             "Tôi xin khai rõ toàn bộ các thiết bị ĐIỆN THOẠI, số SIM rác và tài khoản ZALO, TELEGRAM, SIGNAL tôi đã dùng để phạm tội."),
            ("nội dung các đoạn TIN NHẮN đã xóa trên ZALO, TELEGRAM mà Cơ quan điều tra đã khôi phục nguyên trạng (EV02, EV06)", ["tin nhắn", "tin nhắn đã xóa", "khôi phục tin nhắn", "lịch sử chat"],
             "Những TIN NHẮN đó bị cắt ghép ngữ cảnh chứ tôi không bàn bạc chuyện phạm pháp!",
             "Đọc lại toàn văn bản khôi phục TIN NHẮN đã xóa giữa tôi và đối tượng chỉ đạo tại chứng cứ EV02, tôi thừa nhận đó là nội dung tôi đã nhắn...",
             "Tôi hoàn toàn công nhận toàn bộ nội dung TIN NHẮN đã được Cơ quan điều tra khôi phục trên thiết bị của tôi."),
            ("các cuộc gọi âm thanh/video qua ứng dụng mạng xã hội vào đêm trước và sau khi gây án", ["cuộc gọi", "nhật ký gọi", "gọi video", "gọi telegram"],
             "Tôi chỉ gọi hỏi thăm bạn bè vài câu ngắn ngủi thôi!",
             "Đêm trước khi gây án tôi có thực hiện cuộc gọi kéo dài 35 phút với đầu mối chỉ đạo để chốt phương án cuối cùng...",
             "Tôi xin khai chi tiết nội dung từng cuộc gọi trao đổi kế hoạch phạm tội trước và sau khi gây án."),
            ("danh bạ ĐIỆN THOẠI được lưu bằng ký hiệu mật mã hoặc tên giả nhằm che giấu danh tính đồng phạm", ["danh bạ", "lưu tên giả", "ký hiệu trong danh bạ"],
             "Tên trong danh bạ ĐIỆN THOẠI của tôi lưu sao thì là người đó chứ không có mật mã gì!",
             "Để phòng khi bị kiểm tra ĐIỆN THOẠI, tôi đã lưu số của các đồng phạm dưới tên 'Sửa ống nước', 'Giao gas' kèm mã số riêng...",
             "Tôi xin giải mã toàn bộ các tên lưu giả trong danh bạ ĐIỆN THOẠI tương ứng với từng đối tượng trong đường dây."),
            ("những bức ảnh, video và tệp ghi âm lưu trong thư mục ẩn (Hidden Folder / Kho ảnh khóa) của ĐIỆN THOẠI", ["thư mục ẩn", "kho ảnh khóa", "ảnh trong điện thoại", "video trong máy"],
             "Trong ĐIỆN THOẠI của tôi chỉ có ảnh chụp gia đình và phong cảnh thôi!",
             "Trong phân vùng 'Kho bảo mật' có đặt mật khẩu riêng trên ĐIỆN THOẠI của tôi đang lưu giữ các ảnh chụp biên lai chuyển tiền và tài liệu gốc...",
             "Tôi xin mở khóa thư mục ẩn trên ĐIỆN THOẠI để giao nộp toàn bộ hình ảnh, video chứng cứ cho Cơ quan điều tra."),
            ("việc mua SIM RÁC đã kích hoạt sẵn ở đâu và vứt bỏ SIM, đập vỡ ĐIỆN THOẠI sau mỗi phi vụ", ["mua sim rác", "vứt sim", "đập điện thoại", "thay sim"],
             "Tôi làm mất ĐIỆN THOẠI và SIM cũ chứ không hề vứt bỏ hay đập phá!",
             "Theo quy tắc an toàn của nhóm, cứ xong một việc là tôi phải bẻ gãy SIM RÁC và đổi sang thiết bị mới để cắt đứt dấu vết...",
             "Tôi thừa nhận thủ đoạn liên tục thay đổi SIM RÁC và tiêu hủy ĐIỆN THOẠI sau khi liên lạc với đồng bọn."),
            ("tài khoản TELEGRAM / ZALO ẩn danh mang biệt danh trong hồ sơ vụ án có phải do chính tay bị can lập không", ["nick telegram", "tài khoản ẩn danh", "ai lập nick"],
             "Tài khoản TELEGRAM đó có nhiều người dùng chung chứ không phải của riêng tôi!",
             "Nhưng mã OTP kích hoạt tài khoản TELEGRAM đó được gửi về đúng chiếc SIM đang lắp trong máy của tôi lúc bị bắt quả tang (EV01)...",
             "Tôi xin thừa nhận chính tôi là người tạo lập và trực tiếp điều hành tài khoản TELEGRAM/ZALO ẩn danh đó."),
            ("lịch sử tìm kiếm trên trình duyệt ĐIỆN THOẠI về cách thức thực hiện tội phạm và cách đối phó Công an", ["lịch sử tìm kiếm", "search google", "tra cứu cách đối phó"],
             "Tôi tò mò đọc tin tức pháp luật trên ĐIỆN THOẠI cho biết thôi!",
             "Trước khi thực hiện và khi thấy động, tôi đã liên tục lên mạng tìm kiếm cách xóa dấu vết số và mức án của tội danh này...",
             "Tôi công nhận toàn bộ lịch sử tìm kiếm và tra cứu phục vụ việc thực hiện và che giấu tội phạm trên ĐIỆN THOẠI của tôi.")
        ],

        QA_25_CATEGORIES[22]: [  # TỪ KHÓA: PHẢN CUNG / VU KHỐNG / CÃI / LẬT LỌNG
            ("ý đồ PHẢN CUNG, thay đổi lời khai và vu khống Điều tra viên mớm cung, ép cung của bị can", ["phản cung", "ép cung", "bức cung", "vu khống", "lật cung", "cãi"],
             "Những gì tôi khai hôm trước là do tôi hoảng sợ quá nên nói bừa, hôm nay tôi PHẢN CUNG không công nhận biên bản trước!",
             "Khi Điều tra viên bật lại nguyên văn băng ghi âm, ghi hình có âm thanh (Điều 183 BLTTHS) quay cảnh tôi tự nguyện khai báo rất bình tĩnh hôm trước, tôi biết mình không thể PHẢN CUNG hay vu khống được...",
             "Tôi xin rút lại ý định PHẢN CUNG và xác nhận toàn bộ quá trình hỏi cung đều hoàn toàn khách quan, không hề có mớm cung hay ép cung."),
            ("ai đã bày vẽ hoặc hướng dẫn cho bị can kịch bản 'cứ ra Tòa là PHẢN CUNG và kêu bị ép cung'", ["ai dạy phản cung", "kịch bản phản cung", "luật rừng"],
             "Không ai dạy tôi cả, đó là quyền của tôi!",
             "Trước khi bị bắt, kẻ cầm đầu đã dặn tôi rằng nếu vào trại giam cứ nhận bừa cho qua rồi sau này ra Tòa đồng loạt PHẢN CUNG đổ cho ĐTV ép cung...",
             "Tôi xin khai rõ âm mưu và kịch bản hướng dẫn PHẢN CUNG đồng loạt mà tổ chức tội phạm đã huấn luyện cho chúng tôi."),
            ("tại sao những chi tiết chỉ có người trực tiếp gây án mới biết (không ai mớm cung được) bị can lại khai chính xác ở buổi trước", ["chi tiết chỉ kẻ gây án mới biết", "tự khai ra tang vật"],
             "Đó là do tôi đoán mò mà trùng hợp thôi!",
             "Đúng là vị trí cất giấu tang vật và mật khẩu riêng thì chỉ có chính tôi mới biết để chỉ cho Công an thu giữ, không ai có thể mớm cho tôi được...",
             "Tôi thừa nhận những lời khai nhận tội của tôi là hoàn toàn xuất phát từ sự thật khách quan do chính tôi thực hiện."),
            ("hậu quả pháp lý khi bị can cố tình PHẢN CUNG vô căn cứ trước hệ thống chứng cứ vật chất và điện tử đã khép kín", ["hậu quả phản cung", "mất tình tiết thành khẩn"],
             "Tôi tưởng PHẢN CUNG được thì sẽ thoát tội!",
             "Sau khi được giải thích rằng nếu PHẢN CUNG vô căn cứ trong khi đã có đủ 10 vật chứng độc lập thì vẫn bị kết tội và còn mất luôn tình tiết giảm nhẹ 'thành khẩn khai báo'...",
             "Tôi đã hiểu rõ quy định pháp luật và xin giữ nguyên lời khai thành khẩn nhận tội để được hưởng Điều 51 BLHS."),
            ("thái độ tráo trở, lúc nhận lúc chối nhằm thử thách sự kiên nhẫn của Cơ quan An ninh điều tra", ["tráo trở", "lúc nhận lúc chối", "thử thách đtv"],
             "Tâm lý tôi bất ổn nên lúc nhớ thế này lúc nhớ thế khác thôi!",
             "Tôi biết sự tráo trở của mình không thể làm lung lay được hệ thống chứng cứ khoa học mà Cơ quan điều tra đã thu thập...",
             "Tôi xin cam kết chấm dứt hoàn toàn thái độ tiền hậu bất nhất và thành khẩn hợp tác từ giờ phút này."),
            ("việc bị can định lợi dụng buổi hỏi cung có ghi âm, ghi hình để nói những lời lẽ xuyên tạc, vu khống", ["lợi dụng ghi hình", "nói lời xuyên tạc"],
             "Tôi muốn nói gì trước máy quay là quyền của tôi!",
             "Tôi nhận thức được rằng mọi hành vi ngụy biện, vu khống trước máy ghi âm, ghi hình chỉ càng trở thành bằng chứng ghi nhận thái độ ngoan cố của tôi trước Tòa...",
             "Tôi xin chấp hành nghiêm túc nội quy buồng hỏi cung và trình bày trung thực trước hệ thống ghi âm, ghi hình."),
            ("đối chiếu chữ ký và chữ viết tay 'Tôi đã đọc lại biên bản, công nhận đúng' của chính bị can ở các bút lục trước", ["chữ ký biên bản", "đã đọc lại biên bản", "bút lục"],
             "Lúc đó tôi ký đại vào chứ không đọc kỹ!",
             "Cuối mỗi trang biên bản đều có dòng chữ do chính tay tôi viết 'Đã đọc lại, nội dung đúng như lời tôi khai' và hình ảnh camera quay cảnh tôi đọc rất kỹ suốt 15 phút...",
             "Tôi hoàn toàn công nhận giá trị pháp lý của toàn bộ các biên bản hỏi cung và bản tự khai tôi đã ký."),
            ("cam kết không tái diễn hành vi PHẢN CUNG và giữ vững thái độ ăn năn hối cải cho đến khi xét xử", ["cam kết không phản cung", "giữ vững lời khai"],
             "Tôi sẽ suy nghĩ thêm về việc này.",
             "Tôi đã nhận thức sâu sắc sai lầm của mình và hiểu rằng chỉ có sự thật mới giúp tôi nhận được sự khoan hồng...",
             "Tôi xin cam kết giữ vững lời khai thành khẩn nhận tội từ giai đoạn điều tra, truy tố cho đến khi xét xử tại Tòa án.")
        ],

        QA_25_CATEGORIES[23]: [  # TỪ KHÓA: GIÁM ĐỊNH / VÂN TAY / MÃ BĂM / KHOA HỌC HÌNH SỰ
            ("kết quả GIÁM ĐỊNH kỹ thuật số và MÃ BĂM SHA-256 khẳng định dữ liệu trên máy bị can là nguyên gốc 100%", ["mã băm", "sha-256", "giám định kỹ thuật số", "dữ liệu nguyên gốc"],
             "Tôi không hiểu MÃ BĂM SHA-256 là cái gì nên tôi không công nhận!",
             "Tôi biết thuật toán băm một chiều SHA-256: chỉ cần thay đổi 1 dấu chấm là chuỗi mã băm đổi khác hoàn toàn, nên dữ liệu thu giữ lúc khám xét là nguyên vẹn tuyệt đối...",
             "Tôi hoàn toàn tâm phục khẩu phục trước kết quả GIÁM ĐỊNH dữ liệu điện tử và MÃ BĂM SHA-256 theo Điều 107 BLTTHS."),
            ("kết luận GIÁM ĐỊNH dấu vết đường vân (VÂN TAY) và sinh trắc học thu giữ trực tiếp trên công cụ phạm tội (EV09)", ["vân tay", "dấu vết đường vân", "adn", "sinh trắc học"],
             "Sao lại có VÂN TAY của tôi trên món đồ đó được!",
             "Dấu VÂN TAY của tôi in rõ trên mặt trong của thiết bị và bao bì tang vật nơi người ngoài không thể chạm vào được...",
             "Trước Kết luận GIÁM ĐỊNH dấu VÂN TAY tại chứng cứ EV09, tôi xin nhận chính tay tôi đã chế tạo, cất giấu và sử dụng tang vật đó."),
            ("kết luận GIÁM ĐỊNH giọng nói (음 thanh học hình sự) và khuôn mặt trong các tệp video/ghi âm thu giữ", ["giám định giọng nói", "giám định âm thanh", "giám định khuôn mặt"],
             "Giọng nói trong băng bị rè thế kia làm sao khẳng định là tôi được!",
             "Viện Khoa học hình sự đã GIÁM ĐỊNH tần số âm sắc và đặc điểm phát âm khẳng định trùng khớp 99,9% với mẫu giọng của tôi...",
             "Tôi xin công nhận giọng nói và hình ảnh trong các băng ghi âm, ghi hình chứng cứ chính là của tôi."),
            ("kết luận GIÁM ĐỊNH độ Mật / Tối mật và tính chất nguy hại của các tài liệu thu giữ trên thiết bị của bị can (EV02)", ["giám định độ mật", "tối mật", "tài liệu mật", "giám định tư pháp"],
             "Tôi tưởng mấy văn bản đó hết thời hạn mật hoặc là văn bản thường thôi!",
             "Trên đầu văn bản có đóng dấu đỏ 'TỐI MẬT' rất rõ và Kết luận GIÁM ĐỊNH của cơ quan có thẩm quyền tại EV02 đã khẳng định thuộc Bí mật nhà nước...",
             "Tôi hoàn toàn công nhận Kết luận GIÁM ĐỊNH độ mật và tính chất vi phạm pháp luật của các tài liệu thu giữ."),
            ("kết luận GIÁM ĐỊNH chữ viết, chữ ký và tuổi mực / kỹ thuật làm giả con dấu, tài liệu, tiền giả", ["giám định chữ ký", "tuổi mực", "giám định tiền giả", "con dấu giả"],
             "Bằng mắt thường nhìn giống thật thế kia làm sao biết là giả hay thật!",
             "Kết luận GIÁM ĐỊNH kỹ thuật hình sự bằng kính hiển vi quang phổ đã chỉ rõ dấu vết làm giả, thay trang và ngụy tạo chữ ký của tôi...",
             "Tôi xin thừa nhận toàn bộ hành vi làm giả / sửa chữa tài liệu đúng như Kết luận GIÁM ĐỊNH kỹ thuật hình sự đã chỉ ra."),
            ("kết luận GIÁM ĐỊNH tài chính - kế toán về tổng số tiền thiệt hại và số tiền thu lợi bất chính", ["giám định tài chính", "giám định thiệt hại", "thiệt hại ngân sách"],
             "Con số tính toán thiệt hại đó là quá cao so với thực tế!",
             "Hội đồng GIÁM ĐỊNH tư pháp về tài chính đã đối soát từng chứng từ, hóa đơn và sao kê ngân hàng để ra con số chính xác...",
             "Tôi hoàn toàn đồng ý với Kết luận GIÁM ĐỊNH tài chính và xin chịu trách nhiệm bồi thường, khắc phục hậu quả."),
            ("việc bị can có quyền được thông báo kết quả GIÁM ĐỊNH và giải thích khoa học về các kết luận đó", ["thông báo giám định", "quyền về giám định", "giải thích giám định"],
             "Tôi yêu cầu được xem tận mắt các bản kết luận GIÁM ĐỊNH đó!",
             "Sau khi được Điều tra viên công bố trực tiếp các bản Kết luận GIÁM ĐỊNH hợp pháp có đầy đủ chữ ký, con dấu của cơ quan giám định, tôi đã hiểu rõ...",
             "Tôi xác nhận đã được nghe công bố đầy đủ các Kết luận GIÁM ĐỊNH tư pháp và không có khiếu nại hay yêu cầu giám định lại."),
            ("sự kết hợp giữa GIÁM ĐỊNH khoa học hình sự với dữ liệu trinh sát điện tử tạo thành vòng vây chứng cứ khép kín", ["vòng vây chứng cứ", "chứng cứ khoa học", "không thể chối cãi"],
             "Tôi không còn lý lẽ kỹ thuật nào để phản bác lại các kết luận GIÁM ĐỊNH này nữa.",
             "Sự khớp nối hoàn hảo giữa GIÁM ĐỊNH vật chất và chứng cứ điện tử đã chứng minh toàn bộ sự thật vụ án...",
             "Trước những bằng chứng khoa học hình sự đanh thép, tôi xin thành khẩn nhận tội toàn bộ.")
        ],

        QA_25_CATEGORIES[24]: [  # TỪ KHÓA: LẬP CÔNG / ĐỐI CHẤT / TỰ KHAI / CHỐT BIÊN BẢN
            ("việc chủ động LẬP CÔNG chuộc tội bằng cách cung cấp thông tin mật giúp bắt giữ đồng phạm hoặc ngăn chặn hậu quả mới", ["lập công", "chuộc tội", "điểm t điều 51", "tố giác tội phạm"],
             "Tôi không biết thông tin gì mới để LẬP CÔNG cả!",
             "Nếu tôi cung cấp ngay mật khẩu kho dữ liệu ngầm và địa điểm trốn của tên cầm đầu để Công an bắt giữ thì có được tính là LẬP CÔNG theo điểm t khoản 1 Điều 51 BLHS không?",
             "Để LẬP CÔNG chuộc tội, tôi xin khai báo ngay toàn bộ các mắt xích ngầm, kho vũ khí/dữ liệu dự phòng và nơi ẩn náu của đồng bọn."),
            ("việc tiến hành ĐỐI CHẤT trực tiếp giữa bị can với các đồng phạm và người làm chứng theo Điều 189 BLTTHS", ["đối chất", "điều 189", "gặp mặt đồng phạm", "đối chất trực tiếp"],
             "Tôi không muốn gặp mặt hay ĐỐI CHẤT với bất kỳ ai!",
             "Tôi biết trong buổi ĐỐI CHẤT các đồng phạm sẽ chỉ thẳng mặt tôi vì chính tôi là người giao nhận với họ, nên tôi xin khai thật luôn trước khi ĐỐI CHẤT...",
             "Tôi hoàn toàn sẵn sàng tham gia ĐỐI CHẤT và xác nhận toàn bộ lời khai thành khẩn của mình trước mặt các đồng phạm."),
            ("việc bị can tự tay viết BẢN TỰ KHAI chi tiết và vẽ lại sơ đồ đường dây phạm tội", ["bản tự khai", "viết tự khai", "vẽ sơ đồ đường dây", "tự thú"],
             "Tay tôi đang run lắm, tôi chưa viết BẢN TỰ KHAI ngay được!",
             "Xin Điều tra viên cấp giấy bút để tôi tự tay viết BẢN TỰ KHAI trình bày rõ từ nguyên nhân, động cơ đến toàn bộ hành vi...",
             "Tôi xin tự nguyện viết BẢN TỰ KHAI chi tiết và vẽ sơ đồ toàn bộ mạng lưới đồng phạm ngay tại buồng hỏi cung."),
            ("việc xác nhận động cơ thực sự (vì TIỀN BẠC, bị DỤ DỖ hay mục đích CHỐNG PHÁ) vào biên bản tổng kết", ["chốt động cơ", "nguyên nhân phạm tội", "vì sao phạm tội"],
             "Tôi vẫn mong ghi nhận là tôi chỉ vô tình vi phạm thôi!",
             "Tôi xin xác nhận rõ nguyên nhân dẫn đến hành vi của tôi là do hám lợi TIỀN BẠC kết hợp bị các đối tượng DỤ DỖ, khống chế...",
             f"Tôi xin chốt lại lời khai trung thực về cả động cơ lẫn mục đích thực hiện hành vi phạm tội '{crime_title}'."),
            ("việc giao nộp toàn bộ tài sản, công cụ và ký biên bản niêm phong bổ sung", ["giao nộp bổ sung", "ký niêm phong", "nộp tài sản"],
             "Tôi không còn gì để giao nộp thêm!",
             "Tôi xin ký xác nhận vào biên bản mở niêm phong kiểm tra và giao nộp bổ sung các tài khoản còn lại...",
             "Tôi xin tự nguyện giao nộp toàn bộ mật khẩu, tài sản thu lợi bất chính và ký xác nhận đầy đủ vào các biên bản tố tụng."),
            ("lời xin lỗi của bị can đối với Nhà nước, Nhân dân, cơ quan đơn vị và gia đình", ["xin lỗi", "ăn năn", "hối hận", "lời nói sau cùng"],
             "Tôi chưa biết nói gì lúc này.",
             "Tôi thực sự cảm thấy tội lỗi của mình quá lớn, vừa hại nước hại dân vừa làm khổ VỢ CON, BỐ MẸ...",
             "Tôi xin cúi đầu gửi lời xin lỗi chân thành nhất tới Nhà nước, Nhân dân và gia đình; tôi xin chấp nhận sự trừng phạt và giáo dục của pháp luật."),
            ("việc kiểm tra lại toàn bộ nội dung BIÊN BẢN HỎI CUNG BỊ CAN và tệp ghi âm, ghi hình trước khi ký tên", ["ký biên bản", "đọc lại biên bản", "xác nhận biên bản", "điểm chỉ"],
             "Tôi cần đọc lại thật kỹ từng dòng trước khi ký!",
             "Tôi đã nghe đọc lại toàn bộ BIÊN BẢN HỎI CUNG, thấy ghi chép hoàn toàn chính xác những lời tôi đã trình bày...",
             "Tôi xác nhận BIÊN BẢN HỎI CUNG đã ghi đúng 100% lời khai tự nguyện của tôi. Tôi xin ký tên và điểm chỉ xác nhận."),
            ("cam kết cải tạo tốt và phối hợp với Cơ quan An ninh điều tra trong các giai đoạn tố tụng tiếp theo", ["cam kết cải tạo", "giai đoạn truy tố", "ra tòa"],
             "Tôi sẽ chấp hành theo quy định.",
             "Tôi hứa sẽ giữ nguyên thái độ thành khẩn này khi làm việc với Viện kiểm sát và Hội đồng xét xử...",
             "Tôi xin cam đoan tuyệt đối thành khẩn, tích cực hợp tác với Cơ quan An ninh điều tra, Viện kiểm sát và Tòa án để sớm được làm lại cuộc đời.")
        ]
    }

    qa_4000 = []
    q_counter = 0

    for cat_idx, cat_name in enumerate(QA_25_CATEGORIES):
        cores = cores_25[cat_name]
        for core_idx, (topic_phrase, base_kws, ans_high, ans_mid, ans_low) in enumerate(cores, start=1):
            for tpl_idx, (prefix_tpl, suffix_tpl) in enumerate(interrogator_templates_20, start=1):
                q_counter += 1
                ev_code, ev_desc = ev_list[(q_counter - 1) % len(ev_list)]

                question_text = (
                    f"[Câu {q_counter:04d}] "
                    + prefix_tpl.format(name=suspect_name, role=role_desc, article=short_article)
                    + topic_phrase
                    + suffix_tpl
                )

                # Tạo biến thể câu trả lời giàu sắc thái người thật theo từng mẫu câu hỏi
                if tpl_idx % 4 == 0:
                    high_variant = f"{ans_high} Hơn nữa, nếu cán bộ hỏi về '{topic_phrase[:35]}...' thì phải đưa ra chứng cứ gốc chứ đừng suy diễn!"
                elif tpl_idx % 4 == 1:
                    high_variant = f"Tôi đã trả lời cán bộ rồi: {ans_high}"
                elif tpl_idx % 4 == 2:
                    high_variant = f"{ans_high} (Bị can {suspect_name} tỏ thái độ lươn lẹo, né tránh ánh mắt ĐTV ở câu #{q_counter:04d})."
                else:
                    high_variant = ans_high

                mid_variant = (
                    f"{ans_mid} Đặc biệt khi Điều tra viên đưa ra dữ liệu liên quan đến [{ev_code}] ({ev_desc[:65]}...), "
                    f"tâm lý tôi đang dao động rất mạnh..."
                )
                low_variant = (
                    f"{ans_low} Lời khai này của tôi ở câu #{q_counter:04d} hoàn toàn khớp với chứng cứ [{ev_code}] trong hồ sơ vụ án '{short_article}'."
                )

                qa_4000.append({
                    "id": q_counter,
                    "category": cat_name,
                    "question": question_text,
                    "keywords": base_kws + [f"câu {q_counter}", f"{q_counter:04d}"],
                    "ans_high_res": high_variant,
                    "ans_mid_res": mid_variant,
                    "ans_low_res": low_variant
                })

    _QA_4000_CACHE[crime_title] = qa_4000
    return qa_4000


# ==============================================================================
# CỬA SỔ NGÂN HÀNG 4.000 CÂU HỎI ĐTV - BỊ CAN (CÓ PHÂN TRANG & TÌM TỪ KHÓA SIÊU TỐC)
# ==============================================================================
class QuestionBank4000Dialog(tk.Toplevel):
    def __init__(self, parent_app):
        super().__init__(parent_app)
        self.app = parent_app
        self.title(f"KHO 4.000 CÂU HỎI ĐTV & PHẢN HỒI BỊ CAN (25 CHỦ ĐỀ TỪ KHÓA) — {self.app.current_crime}")
        self.geometry("1180x720")
        self.configure(bg="#091E3A")
        self.grab_set()

        case_data = SECURITY_CRIMES_DB[self.app.current_group][self.app.current_crime]
        self.all_qa = generate_4000_qa_for_case(self.app.current_crime, case_data)
        self.page_size = 200
        self.current_page = 0
        self.filtered_items = []

        top_bar = tk.Frame(self, bg="#091E3A", pady=6, padx=10)
        top_bar.pack(fill=tk.X)
        tk.Label(
            top_bar,
            text=f"📚 NGÂN HÀNG {len(self.all_qa):,d} CÂU HỎI ĐTV & TRẢ LỜI BỊ CAN — {case_data['suspect']}",
            font=("Segoe UI", 11, "bold"),
            fg="#D4AF37",
            bg="#091E3A"
        ).pack(side=tk.LEFT)

        self.lbl_count_status = tk.Label(
            top_bar,
            text="Đang hiển thị: 4.000 câu",
            font=("Consolas", 9, "bold"),
            fg="#34D399",
            bg="#091E3A"
        )
        self.lbl_count_status.pack(side=tk.RIGHT)

        # Thanh lọc theo 25 chủ đề & Các nút Từ khóa nhanh
        filter_bar = tk.Frame(self, bg="#F1F5F9", pady=6, padx=10)
        filter_bar.pack(fill=tk.X)

        tk.Label(filter_bar, text="Chọn 1 trong 25 Chủ đề:", font=("Segoe UI", 9, "bold"), bg="#F1F5F9").pack(side=tk.LEFT)
        self.cmb_cat = ttk.Combobox(
            filter_bar,
            state="readonly",
            font=("Segoe UI", 9, "bold"),
            width=46,
            values=["-- Tất cả 25 Chủ đề (4.000 câu hỏi & trả lời) --"] + QA_25_CATEGORIES
        )
        self.cmb_cat.current(0)
        self.cmb_cat.pack(side=tk.LEFT, padx=6)
        self.cmb_cat.bind("<<ComboboxSelected>>", lambda e: self._apply_filter(reset_page=True))

        tk.Label(filter_bar, text="Gõ từ khóa (VD: thời gian, vợ, con, bao nhiêu người, với ai...):", font=("Segoe UI", 9, "bold"), bg="#F1F5F9").pack(side=tk.LEFT, padx=(6, 2))
        self.ent_search = tk.Entry(filter_bar, font=("Segoe UI", 9), width=26, bg="#FFFFFF")
        self.ent_search.pack(side=tk.LEFT, padx=4)
        self.ent_search.bind("<KeyRelease>", lambda e: self._apply_filter(reset_page=True))

        # Hàng nút bấm Từ khóa siêu tốc
        kw_bar = tk.Frame(self, bg="#E2E8F0", pady=4, padx=10)
        kw_bar.pack(fill=tk.X)
        tk.Label(kw_bar, text="⚡ Lọc nhanh theo từ khóa:", font=("Segoe UI", 8, "bold"), bg="#E2E8F0", fg="#1E293B").pack(side=tk.LEFT, padx=(0, 4))

        quick_keywords = [
            ("Tất cả (4000)", ""),
            ("⏱ Thời gian / Khi nào", "thời gian"),
            ("👨‍👩‍👧 Vợ / Con", "vợ"),
            ("👥 Bao nhiêu người", "bao nhiêu người"),
            ("🤝 Phạm tội với ai", "phạm tội với ai"),
            ("📍 Ở đâu", "ở đâu"),
            ("⚙ Như thế nào", "như thế nào"),
            ("💵 Bao nhiêu tiền", "bao nhiêu tiền"),
            ("🏠 Bố mẹ / Họ hàng", "bố mẹ"),
            ("💔 Người yêu / Bồ", "người yêu"),
            ("📱 Điện thoại / Zalo", "điện thoại"),
            ("🛡 Ngoại phạm", "ngoại phạm"),
            ("🐍 Lươn lẹo / Phản cung", "phản cung")
        ]
        for lbl_k, val_k in quick_keywords:
            tk.Button(
                kw_bar,
                text=lbl_k,
                font=("Segoe UI", 8, "bold"),
                bg="#FFFFFF",
                fg="#091E3A",
                padx=5,
                pady=1,
                command=lambda v=val_k: self._set_quick_kw(v)
            ).pack(side=tk.LEFT, padx=2)

        body = tk.Frame(self, bg="#F1F5F9", padx=10, pady=6)
        body.pack(fill=tk.BOTH, expand=True)

        list_frame = tk.LabelFrame(body, text=" DANH SÁCH CÂU HỎI TRONG KHO 4.000 CÂU (BẤM CHỌN ĐỂ XEM 3 MỨC ĐỘ TRẢ LỜI CỦA BỊ CAN) ", font=("Segoe UI", 9, "bold"), bg="#FFFFFF")
        list_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 6))

        self.listbox = tk.Listbox(list_frame, font=("Segoe UI", 9), bg="#F8FAFC", fg="#0F172A", selectbackground="#1D4ED8", selectforeground="#FFFFFF", height=13)
        sb = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=4, pady=4)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.listbox.bind("<<ListboxSelect>>", self._on_select_item)

        # Thanh chuyển trang (giúp duyệt 4.000 câu không bao giờ bị giật lag)
        page_bar = tk.Frame(body, bg="#F1F5F9")
        page_bar.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(page_bar, text="⏮ Trang trước", command=self._prev_page).pack(side=tk.LEFT, padx=2)
        self.lbl_page_info = tk.Label(page_bar, text="Trang 1 / 20", font=("Segoe UI", 9, "bold"), bg="#F1F5F9", fg="#1E3A8A")
        self.lbl_page_info.pack(side=tk.LEFT, padx=10)
        ttk.Button(page_bar, text="Trang tiếp ⏭", command=self._next_page).pack(side=tk.LEFT, padx=2)

        preview_frame = tk.LabelFrame(body, text=" CHI TIẾT CÂU TRẢ LỜI CỦA BỊ CAN Ở 3 TRẠNG THÁI (CHỐI TỘI LƯƠN LẸO / DAO ĐỘNG / THÀNH KHẨN) ", font=("Segoe UI", 9, "bold"), bg="#FFFFFF")
        preview_frame.pack(fill=tk.X)
        self.txt_preview = scrolledtext.ScrolledText(preview_frame, height=8, font=("Segoe UI", 9), bg="#0F172A", fg="#F8FAFC", wrap=tk.WORD, padx=8, pady=6)
        self.txt_preview.pack(fill=tk.X, padx=4, pady=4)

        bot_bar = tk.Frame(self, bg="#091E3A", pady=8, padx=10)
        bot_bar.pack(fill=tk.X)
        tk.Button(
            bot_bar,
            text="🎙 ĐẶT CÂU HỎI NÀY CHO BỊ CAN NGAY LẬP TỨC",
            font=("Segoe UI", 10, "bold"),
            bg="#D4AF37",
            fg="#091E3A",
            padx=14,
            pady=4,
            cursor="hand2",
            command=self._ask_selected_now
        ).pack(side=tk.LEFT, padx=6)

        tk.Button(
            bot_bar,
            text="📥 Đưa câu hỏi vào ô nhập liệu để sửa thêm",
            font=("Segoe UI", 9, "bold"),
            bg="#1E3A8A",
            fg="#FFFFFF",
            padx=10,
            pady=4,
            command=self._copy_to_input
        ).pack(side=tk.LEFT, padx=6)

        tk.Button(bot_bar, text="Đóng", font=("Segoe UI", 9), command=self.destroy).pack(side=tk.RIGHT, padx=6)

        self._apply_filter(reset_page=True)

    def _set_quick_kw(self, kw_str: str):
        self.cmb_cat.current(0)
        self.ent_search.delete(0, tk.END)
        if kw_str:
            self.ent_search.insert(0, kw_str)
        self._apply_filter(reset_page=True)

    def _apply_filter(self, reset_page=False):
        if reset_page:
            self.current_page = 0
        cat = self.cmb_cat.get()
        kw = self.ent_search.get().strip().lower()
        self.filtered_items = []

        for item in self.all_qa:
            if not cat.startswith("--") and item.get("category") != cat:
                continue
            if kw:
                blob = (item.get("question", "") + " " + " ".join(item.get("keywords", []))).lower()
                if kw not in blob:
                    continue
            self.filtered_items.append(item)

        self._render_current_page()

    def _render_current_page(self):
        self.listbox.delete(0, tk.END)
        total = len(self.filtered_items)
        max_page = max(1, (total + self.page_size - 1) // self.page_size)
        self.current_page = max(0, min(self.current_page, max_page - 1))

        start_idx = self.current_page * self.page_size
        end_idx = min(total, start_idx + self.page_size)
        self.page_slice = self.filtered_items[start_idx:end_idx]

        for item in self.page_slice:
            self.listbox.insert(tk.END, item.get("question", ""))

        self.lbl_count_status.config(text=f"Tìm thấy: {total:,d} / 4,000 câu")
        self.lbl_page_info.config(text=f"Trang {self.current_page + 1} / {max_page} (Hiển thị câu {start_idx + 1} -> {end_idx})")

        if self.page_slice:
            self.listbox.selection_set(0)
            self._on_select_item()

    def _prev_page(self):
        if self.current_page > 0:
            self.current_page -= 1
            self._render_current_page()

    def _next_page(self):
        total = len(self.filtered_items)
        max_page = max(1, (total + self.page_size - 1) // self.page_size)
        if self.current_page < max_page - 1:
            self.current_page += 1
            self._render_current_page()

    def _on_select_item(self, event=None):
        sel = self.listbox.curselection()
        if not sel or sel[0] >= len(self.page_slice):
            return
        item = self.page_slice[sel[0]]
        self.txt_preview.delete("1.0", tk.END)
        self.txt_preview.insert(
            tk.END,
            f"📌 CHỦ ĐỀ: {item.get('category', '')} | Từ khóa nhận diện: {', '.join(item.get('keywords', [])[:6])}\n"
            f"👮 CÂU HỎI ĐTV: {item.get('question', '')}\n"
            f"----------------------------------------------------------------------------------------------------\n"
            f"🔴 KHI NGOAN CỐ / CHỐI TỘI / LƯƠN LẸO (>65%):\n   “{item.get('ans_high_res', '')}”\n\n"
            f"🟡 KHI BẮT ĐẦU DAO ĐỘNG / MÂU THUẪN (31% - 65%):\n   “{item.get('ans_mid_res', '')}”\n\n"
            f"🟢 KHI SỤP ĐỔ PHÒNG TUYẾN / THÀNH KHẨN NHẬN TỘI (<=30%):\n   “{item.get('ans_low_res', '')}”\n"
        )

    def _get_clean_question(self):
        sel = self.listbox.curselection()
        if not sel or sel[0] >= len(self.page_slice):
            return ""
        raw_q = self.page_slice[sel[0]].get("question", "")
        return re.sub(r"^\[Câu \d+\]\s*", "", raw_q).strip()

    def _copy_to_input(self):
        q = self._get_clean_question()
        if q:
            self.app.ent_question.delete(0, tk.END)
            self.app.ent_question.insert(0, q)
            self.destroy()

    def _ask_selected_now(self):
        q = self._get_clean_question()
        if q:
            self.destroy()
            self.app._process_interrogation_turn(q, preset_tag="CUSTOM")


# ==============================================================================
# TÍCH HỢP CHẾ ĐỘ ĐỘ KHÓ CAO (5 CHỐT TÂM LÝ) & BỘ SO KHỚP 4.000 CÂU HỎI
# ==============================================================================
_base_init_interrogate_v6 = C500InvestigationSimulatorV5._init_tab_interrogate
_base_load_case_v6 = C500InvestigationSimulatorV5._load_selected_case_data
_base_process_turn_v6 = C500InvestigationSimulatorV5._process_interrogation_turn
_base_present_ev_v6 = C500InvestigationSimulatorV5.present_evidence_to_ai


def _hardcore_init_tab_interrogate(self):
    self.difficulty_idx = 2  # Mặc định Độ khó 3 (Khó - Chuyên sâu)
    self.tactical_locks = {
        "LOCK_TIME": False,       # Chốt 1: Thời gian / Khi nào / Mấy giờ
        "LOCK_PLACE": False,      # Chốt 2: Ở đâu / Địa điểm / Ngoại phạm
        "LOCK_ACCOMPLICE": False, # Chốt 3: Phạm tội với ai / Bao nhiêu người
        "LOCK_MOTIVE": False,     # Chốt 4: Tiền bạc / Vợ con / Bị dụ dỗ
        "LOCK_PURPOSE": False     # Chốt 5: Mục đích xâm phạm ANQG / Lỗi cố ý
    }
    self.asked_questions_history = set()

    _base_init_interrogate_v6(self)

    # Thêm thanh chọn Độ khó Ví dụ & Trạng thái 5 Chốt Khóa Tâm lý vào Cột Trái (box2)
    box2 = self.lbl_tactic_hint.master
    diff_frame = tk.Frame(box2, bg="#FFFFFF")
    diff_frame.pack(fill=tk.X, pady=(2, 2))

    tk.Label(diff_frame, text="🔥 Chọn Độ khó Ví dụ Thực hành:", bg="#FFFFFF", font=("Segoe UI", 8, "bold"), fg="#991B1B").pack(anchor=tk.W)
    self.cmb_difficulty = ttk.Combobox(
        diff_frame,
        state="readonly",
        font=("Segoe UI", 8, "bold"),
        values=[d[0] for d in DIFFICULTY_LEVELS]
    )
    self.cmb_difficulty.current(self.difficulty_idx)
    self.cmb_difficulty.pack(fill=tk.X, pady=1)
    self.cmb_difficulty.bind("<<ComboboxSelected>>", self._on_difficulty_changed)

    self.lbl_locks_status = tk.Label(
        box2,
        text="🔒 5 Chốt Khóa Bị Can: [⏳Thời gian] [📍Ở đâu] [👥Với ai/Mấy người] [💵Tiền/Vợ con] [🎯Mục đích]",
        bg="#FEE2E2",
        fg="#991B1B",
        font=("Consolas", 8, "bold"),
        justify=tk.LEFT,
        wraplength=465,
        padx=4,
        pady=3
    )
    self.lbl_locks_status.pack(fill=tk.X, pady=(2, 1))

    # Gắn nút mở Kho 4.000 câu hỏi vào hàng chọn câu hỏi mẫu
    sample_row = self.cmb_sample_questions.master
    for child in list(sample_row.winfo_children()):
        if isinstance(child, tk.Button) and "Kho" in child.cget("text"):
            child.destroy()

    tk.Button(
        sample_row,
        text="📚 Mở Kho 4.000 Câu hỏi & Từ khóa (25 Chủ đề)",
        font=("Segoe UI", 8, "bold"),
        bg="#D4AF37",
        fg="#091E3A",
        padx=8,
        pady=2,
        cursor="hand2",
        command=lambda: QuestionBank4000Dialog(self)
    ).pack(side=tk.RIGHT, padx=4)


def _on_difficulty_changed(self, event=None):
    self.difficulty_idx = self.cmb_difficulty.current()
    diff_name, diff_cfg = DIFFICULTY_LEVELS[self.difficulty_idx]
    self._append_log(
        f"[HỆ THỐNG ĐỘ KHÓ]: Đã chuyển sang [{diff_name}].\n"
        f" -> Yêu cầu tối thiểu {diff_cfg['min_ev_to_break']}/10 vật chứng và mở {diff_cfg['require_locks']}/5 chốt tâm lý (Thời gian, Ở đâu, Với ai/Bao nhiêu người, Tiền/Vợ con, Mục đích) để khuất phục bị can!",
        "system"
    )
    self._update_locks_badge()


def _update_locks_badge(self):
    if not hasattr(self, "lbl_locks_status"):
        return
    l_map = [
        ("LOCK_TIME", "Thời gian/Khi nào"),
        ("LOCK_PLACE", "Ở đâu/Ngoại phạm"),
        ("LOCK_ACCOMPLICE", "Với ai/Mấy người"),
        ("LOCK_MOTIVE", "Tiền/Vợ con"),
        ("LOCK_PURPOSE", "Mục đích")
    ]
    parts = []
    opened_cnt = 0
    for key, label in l_map:
        if self.tactical_locks.get(key, False):
            parts.append(f"✅{label}")
            opened_cnt += 1
        else:
            parts.append(f"🔒{label}")

    bg_c = "#DCFCE7" if opened_cnt >= 4 else "#FEF3C7" if opened_cnt >= 2 else "#FEE2E2"
    fg_c = "#065F46" if opened_cnt >= 4 else "#92400E" if opened_cnt >= 2 else "#991B1B"
    self.lbl_locks_status.config(
        text=f"🔑 Chốt tâm lý đã mở ({opened_cnt}/5): " + " | ".join(parts),
        bg=bg_c,
        fg=fg_c
    )


def _hardcore_load_case(self, reset_log=True):
    if hasattr(self, "tactical_locks"):
        for k in self.tactical_locks:
            self.tactical_locks[k] = False
        self.asked_questions_history.clear()
    _base_load_case_v6(self, reset_log=reset_log)
    self._update_locks_badge()


def _evaluate_keyword_locks_and_match_4000(self, question: str, preset_tag: str, case_data: dict):
    """
    1. Kiểm tra các từ khóa chiến thuật trong câu hỏi của ĐTV để mở 5 Chốt Khóa Tâm lý:
       - Thời gian / Khi nào / Mấy giờ
       - Ở đâu / Địa điểm / Ngoại phạm
       - Phạm tội với ai / Bao nhiêu người / Đồng phạm
       - Tiền bạc / Vợ con / Bố mẹ / Bị dụ dỗ
       - Mục đích / Nhận thức / Cấu thành tội phạm
    2. Tìm câu trả lời sát nhất trong kho 4.000 câu của vụ án hiện tại.
    """
    q_clean = re.sub(r"^\[Câu \d+\]\s*", "", question.strip()).lower()

    # Mở các chốt khóa tâm lý khi ĐTV hỏi trúng từ khóa
    if any(k in q_clean for k in ["thời gian", "khi nào", "mấy giờ", "ngày nào", "bao lâu", "lúc nào", "lịch trình"]):
        self.tactical_locks["LOCK_TIME"] = True
    if any(k in q_clean for k in ["ở đâu", "địa điểm", "chỗ nào", "hiện trường", "ngoại phạm", "không có mặt", "bts", "camera"]):
        self.tactical_locks["LOCK_PLACE"] = True
    if preset_tag == "TRACE_NETWORK" or any(k in q_clean for k in ["với ai", "cùng ai", "bao nhiêu người", "mấy người", "đồng phạm", "đồng bọn", "ai chỉ đạo", "ai rủ"]):
        self.tactical_locks["LOCK_ACCOMPLICE"] = True
    if preset_tag in ("MONEY_MOTIVE", "LURED_MOTIVE", "COERCED_MOTIVE", "RAPPORT_FAMILY") or any(
        k in q_clean for k in ["vợ", "con", "bố mẹ", "người yêu", "bạn bè", "bao nhiêu tiền", "tiền", "usdt", "nợ", "dụ dỗ", "lừa", "ép"]
    ):
        self.tactical_locks["LOCK_MOTIVE"] = True
    if preset_tag == "PROVE_PURPOSE" or any(k in q_clean for k in ["mục đích", "chống nhà nước", "chống chính quyền", "nhận thức", "hậu quả", "cố ý"]):
        self.tactical_locks["LOCK_PURPOSE"] = True

    self._update_locks_badge()

    # Quét siêu tốc kho 4.000 câu của tội danh hiện hành
    qa_4000 = generate_4000_qa_for_case(self.current_crime, case_data)
    q_words = [w for w in re.findall(r"\w+", q_clean) if len(w) > 2]

    # Bảng ánh xạ từ khóa ưu tiên cao sang Chủ đề trong 25 Chủ đề
    priority_kw_map = [
        (["thời gian", "khi nào", "mấy giờ", "ngày nào", "bao lâu", "đêm hôm đó"], QA_25_CATEGORIES[10]),
        (["vợ", "chồng", "con cái", "con trai", "con gái", "nuôi con", "vợ con"], QA_25_CATEGORIES[11]),
        (["bao nhiêu người", "mấy người", "tổng cộng mấy", "đi mấy người"], QA_25_CATEGORIES[12]),
        (["phạm tội với ai", "làm với ai", "cùng ai", "với ai", "bàn bạc với ai"], QA_25_CATEGORIES[13]),
        (["ở đâu", "địa điểm nào", "chỗ nào", "giấu ở đâu", "hẹn gặp ở đâu"], QA_25_CATEGORIES[14]),
        (["như thế nào", "bằng cách nào", "làm sao", "thao tác thế nào"], QA_25_CATEGORIES[15]),
        (["bao nhiêu tiền", "mấy tỷ", "mấy trăm triệu", "chia bao nhiêu", "ăn chia"], QA_25_CATEGORIES[16]),
        (["bố mẹ", "bố", "mẹ", "anh em", "em rể", "họ hàng", "ở quê"], QA_25_CATEGORIES[17]),
        (["người yêu", "bạn gái", "bồ", "nhân tình", "mỹ nhân kế"], QA_25_CATEGORIES[18]),
        (["bạn bè", "bạn thân", "đồng nghiệp", "cấp trên", "sếp"], QA_25_CATEGORIES[19]),
        (["ngoại phạm", "không có mặt", "ở nhà ngủ", "đi vắng"], QA_25_CATEGORIES[20]),
        (["điện thoại", "zalo", "telegram", "sim rác", "tin nhắn", "cuộc gọi"], QA_25_CATEGORIES[21]),
        (["phản cung", "ép cung", "vu khống", "lật cung", "tráo trở"], QA_25_CATEGORIES[22]),
        (["vân tay", "mã băm", "sha-256", "giám định", "adn", "tuổi mực"], QA_25_CATEGORIES[23]),
        (["lập công", "đối chất", "bản tự khai", "ký biên bản", "xin lỗi"], QA_25_CATEGORIES[24])
    ]

    preferred_cat = None
    for kw_group, target_cat in priority_kw_map:
        if any(k in q_clean for k in kw_group):
            preferred_cat = target_cat
            break

    best_item = None
    best_score = 0

    for item in qa_4000:
        item_q_clean = re.sub(r"^\[Câu \d+\]\s*", "", item.get("question", "")).strip().lower()
        if q_clean == item_q_clean:
            best_item = item
            best_score = 1000
            break

        score = 0
        if preferred_cat and item.get("category") == preferred_cat:
            score += 12
        for kw in item.get("keywords", []):
            kw_l = kw.lower().strip()
            if kw_l and kw_l in q_clean:
                score += 8
        for w in q_words:
            if w in item_q_clean:
                score += 1

        if score > best_score:
            best_score = score
            best_item = item

    return best_item, best_score


def _hardcore_process_turn(self, question: str, preset_tag: str = "CUSTOM"):
    diff_idx = getattr(self, "difficulty_idx", 2)
    diff_name, diff_cfg = DIFFICULTY_LEVELS[diff_idx]
    q_norm = question.strip().lower()

    # 1. Ở độ khó Cao: Bắt lỗi hỏi lặp lại câu cũ hoặc hỏi câu quá ngắn/chung chung (<12 ký tự)
    if preset_tag == "CUSTOM" and diff_cfg["regen_on_weak"] > 0:
        if q_norm in self.asked_questions_history:
            regen = diff_cfg["regen_on_weak"]
            self.resistance_score = min(100, self.resistance_score + regen)
            self._update_meters()
            self._append_log(
                f"  [🔥 ĐỘ KHÓ CAO - BỊ CAN BẮT BÀI]: ĐTV lặp lại câu hỏi cũ! Bị can nhận thấy ĐTV đang bế tắc nên củng cố tâm lý chống đối (Ngoan cố hồi phục +{regen}%).",
                "audit_warn"
            )
        elif len(q_norm) < 12:
            regen = max(4, diff_cfg["regen_on_weak"] // 2)
            self.resistance_score = min(100, self.resistance_score + regen)
            self._update_meters()
            self._append_log(
                f"  [🔥 ĐỘ KHÓ CAO - CÂU HỎI QUÁ NGẮN]: Câu hỏi thiếu thông tin truy vấn cụ thể (thời gian, ở đâu, với ai...), bị can dễ dàng lươn lẹo (Ngoan cố +{regen}%).",
                "audit_warn"
            )
    self.asked_questions_history.add(q_norm)

    case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
    matched_item, match_score = self._evaluate_keyword_locks_and_match_4000(question, preset_tag, case_data)

    prev_res = self.resistance_score
    _base_process_turn_v6(self, question, preset_tag=preset_tag)

    # 2. Điều chỉnh độ giảm Ngoan cố theo Hệ số Độ khó & Kiểm tra Lá chắn Tâm lý (Shield Floor)
    if self.resistance_score < prev_res:
        raw_drop = prev_res - self.resistance_score
        adjusted_drop = max(2, int(raw_drop * diff_cfg["res_Drop_mult"]))
        new_res = prev_res - adjusted_drop

        opened_locks = sum(1 for v in self.tactical_locks.values() if v)
        ev_cnt = len(self.presented_evidences)

        # Nếu chưa mở đủ số Chốt tâm lý hoặc chưa tung đủ Vật chứng theo Độ khó -> Bị chặn ở ngưỡng Shield Floor
        if opened_locks < diff_cfg["require_locks"] or ev_cnt < diff_cfg["min_ev_to_break"]:
            floor_val = diff_cfg["shield_floor"]
            if new_res < floor_val:
                new_res = floor_val
                self._append_log(
                    f"  [🛡 LÁ CHẮN ĐỘ KHÓ {diff_idx + 1}]: Bị can vẫn giữ chốt phòng thủ (Ngoan cố không thể xuống dưới {floor_val}%)! "
                    f"Cần mở đủ {diff_cfg['require_locks']}/5 Chốt từ khóa (Hiện có: {opened_locks}/5) VÀ công bố tối thiểu {diff_cfg['min_ev_to_break']}/10 Vật chứng (Hiện có: {ev_cnt}/10).",
                    "system"
                )
        self.resistance_score = new_res
        self._update_meters()

    # 3. Nếu câu hỏi khớp thêm thông tin chi tiết trong Kho 4.000 câu, bổ sung lời khai sát từ khóa
    if matched_item and match_score >= 12 and preset_tag == "CUSTOM":
        if self.resistance_score <= 30:
            extra_ans = matched_item.get("ans_low_res", "")
            tag_s = "suspect_confess"
        elif self.resistance_score <= 65:
            extra_ans = matched_item.get("ans_mid_res", "")
            tag_s = "suspect"
        else:
            extra_ans = matched_item.get("ans_high_res", "")
            tag_s = "suspect"

        self._append_log(
            f"  ↳ [🎯 PHẢN HỒI CHI TIẾT THEO TỪ KHÓA ({matched_item['category'].split('(')[0].strip()})]:\n"
            f"    “{extra_ans}”",
            tag_s
        )


def _hardcore_present_evidence(self, ev_code: str):
    diff_idx = getattr(self, "difficulty_idx", 2)
    _, diff_cfg = DIFFICULTY_LEVELS[diff_idx]

    # Nếu tung vật chứng khi chưa hỏi mở khóa chặt lời khai ban đầu (Chưa mở ít nhất 1 chốt tâm lý ở độ khó cao)
    opened_locks = sum(1 for v in self.tactical_locks.values() if v)
    if diff_idx >= 2 and opened_locks == 0 and len(self.presented_evidences) == 0:
        self._append_log(
            "  [⚠ LỖI CHIẾN THUẬT Ở ĐỘ KHÓ CAO]: ĐTV tung ngay vật chứng khi chưa đặt câu hỏi khóa chặt lời khai về Thời gian, Địa điểm, Ngoại phạm! "
            "Bị can lập tức nhìn theo vật chứng để bịa lời khai đối phó!",
            "audit_warn"
        )
        self.resistance_score = min(100, self.resistance_score + 8)

    _base_present_ev_v6(self, ev_code)


C500InvestigationSimulatorV5._init_tab_interrogate = _hardcore_init_tab_interrogate
C500InvestigationSimulatorV5._on_difficulty_changed = _on_difficulty_changed
C500InvestigationSimulatorV5._update_locks_badge = _update_locks_badge
C500InvestigationSimulatorV5._load_selected_case_data = _hardcore_load_case
C500InvestigationSimulatorV5._evaluate_keyword_locks_and_match_4000 = _evaluate_keyword_locks_and_match_4000
C500InvestigationSimulatorV5._process_interrogation_turn = _hardcore_process_turn
# ==============================================================================
# BẢN NÂNG CẤP HOÀN THIỆN v9.1:
# - Đã bỏ tên "Điều tra viên Phan Hải Long" trong buồng hỏi cung (chuyển thành
#   "ĐIỀU TRA VIÊN AN NINH / ĐTV ANĐT" chuẩn quy trình tố tụng).
# - Tích hợp sẵn Bộ phát Giọng nói Tiếng Việt (Nam/Nữ) 3 tầng không cần cài đặt.
# - Dựng 3D Điều tra viên (Ảnh 1, 2, 3) & Trang phục Bị can áo xanh 2 túi (Ảnh 4).
# - Gắn Logo Học viện ANND C500 (Ảnh 5) vào Banner (Ảnh 6) & Giữ tên Tác giả.
# - Khôi phục Thanh câu hỏi ĐTV (Ảnh 7) + Nút Kho 4.000 Câu hỏi (Ảnh 8) gọn gàng.
# ==============================================================================
import base64
import ctypes
import math
import random
import subprocess
import tempfile
import threading
import traceback
import urllib.parse
import urllib.request


# ------------------------------------------------------------------------------
# 1. BỘ PHÁT GIỌNG ĐỌC TIẾNG VIỆT CHUẨN (TỰ ĐỘNG PHÂN BIỆT GIỌNG NAM / NỮ)
# ------------------------------------------------------------------------------
class WindowsNativeVoiceEngine:
    """
    Bộ phát Giọng nói Tiếng Việt 3 tầng trên Windows:
    - Tầng 1: Giọng AI Neural Tiếng Việt phân biệt Nam (vi-VN-NamMinhNeural) & Nữ (vi-VN-HoaiMyNeural).
    - Tầng 2: Giọng Google Tiếng Việt chuẩn (tl=vi) tích hợp sẵn qua urllib + winmm.dll.
    - Tầng 3: Giọng Offline Windows SAPI5 mã hóa chuẩn UTF-16LE Base64.
    """
    def __init__(self):
        self.enabled = True
        self._speak_id = 0
        self._edge_tts_checked = False
        self._has_edge_tts = False

    def _check_or_install_edge_tts(self):
        if self._edge_tts_checked:
            return self._has_edge_tts
        self._edge_tts_checked = True
        try:
            import edge_tts  # noqa
            self._has_edge_tts = True
        except ImportError:
            try:
                create_no_window = 0x08000000 if os.name == "nt" else 0
                subprocess.run(
                    ["python", "-m", "pip", "install", "edge-tts", "--quiet"],
                    creationflags=create_no_window,
                    timeout=12
                )
                import edge_tts  # noqa
                self._has_edge_tts = True
            except Exception:
                self._has_edge_tts = False
        return self._has_edge_tts

    def stop_current(self):
        self._speak_id += 1
        if os.name == "nt":
            try:
                ctypes.windll.winmm.mciSendStringW("close c500_vn_voice", None, 0, 0)
            except Exception:
                pass

    def _split_vietnamese_chunks(self, text: str, max_len: int = 165) -> list:
        clean = re.sub(r"[\"'`“”‘’\r\n]+", " ", text).strip()
        clean = re.sub(r"\[[^\]]*\]", "", clean).strip()
        parts = re.split(r"(?<=[\.\!\?\;\:\,])\s+", clean)
        chunks = []
        current = ""
        for p in parts:
            if not p:
                continue
            if len(current) + len(p) + 1 <= max_len:
                current = f"{current} {p}".strip()
            else:
                if current:
                    chunks.append(current)
                current = p[:max_len]
        if current:
            chunks.append(current)
        return chunks[:4]

    def _play_mp3_via_winmm(self, mp3_path: str, my_id: int, speed: int = 1040):
        if os.name != "nt" or my_id != self._speak_id:
            return
        mci = ctypes.windll.winmm.mciSendStringW
        alias = "c500_vn_voice"
        mci(f"close {alias}", None, 0, 0)
        cmd_open = f'open "{mp3_path}" type mpegvideo alias {alias}'
        if mci(cmd_open, None, 0, 0) == 0:
            mci(f"set {alias} speed {speed}", None, 0, 0)
            mci(f"play {alias} wait", None, 0, 0)
            mci(f"close {alias}", None, 0, 0)

    def speak(self, text: str, is_female: bool = False):
        if not self.enabled or not text:
            return

        self.stop_current()
        my_id = self._speak_id
        chunks = self._split_vietnamese_chunks(text)
        if not chunks:
            return

        def _worker():
            temp_dir = tempfile.gettempdir()
            mp3_file = os.path.join(temp_dir, f"c500_tts_vn_{my_id}.mp3")

            # Tầng 1: Giọng AI Neural Tiếng Việt (Nam Minh / Hoài My)
            if self._check_or_install_edge_tts():
                try:
                    import asyncio
                    import edge_tts

                    voice_name = "vi-VN-HoaiMyNeural" if is_female else "vi-VN-NamMinhNeural"
                    full_text = " ".join(chunks)

                    async def _gen_voice():
                        communicate = edge_tts.Communicate(full_text, voice_name, rate="+8%")
                        await communicate.save(mp3_file)

                    asyncio.run(_gen_voice())
                    if os.path.exists(mp3_file) and os.path.getsize(mp3_file) > 200:
                        self._play_mp3_via_winmm(mp3_file, my_id, speed=1000)
                        try:
                            os.remove(mp3_file)
                        except Exception:
                            pass
                        return
                except Exception:
                    pass

            # Tầng 2: Giọng Google Tiếng Việt tích hợp sẵn (tl=vi)
            google_ok = False
            for idx, chunk_str in enumerate(chunks):
                if my_id != self._speak_id:
                    return
                try:
                    q_enc = urllib.parse.quote(chunk_str)
                    url = f"https://translate.google.com/translate_tts?ie=UTF-8&client=tw-ob&tl=vi&q={q_enc}"
                    req = urllib.request.Request(
                        url,
                        headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
                    )
                    chunk_mp3 = os.path.join(temp_dir, f"c500_gtts_{my_id}_{idx}.mp3")
                    with urllib.request.urlopen(req, timeout=5) as resp:
                        data = resp.read()
                    if data and len(data) > 200:
                        with open(chunk_mp3, "wb") as f:
                            f.write(data)
                        google_ok = True
                        spd = 1040 if is_female else 980
                        self._play_mp3_via_winmm(chunk_mp3, my_id, speed=spd)
                        try:
                            os.remove(chunk_mp3)
                        except Exception:
                            pass
                except Exception:
                    break

            if google_ok:
                return

            # Tầng 3: Dự phòng Offline SAPI5 mã hóa UTF-16LE Base64
            try:
                full_vn = " ".join(chunks)
                ps_script = f"""
                Add-Type -AssemblyName System.Speech
                $synth = New-Object System.Speech.Synthesis.SpeechSynthesizer
                $synth.Rate = 1
                foreach ($v in $synth.GetInstalledVoices()) {{
                    if ($v.VoiceInfo.Culture.Name -like 'vi*' -or $v.VoiceInfo.Name -match 'An|Linh|Viet') {{
                        $synth.SelectVoice($v.VoiceInfo.Name)
                        break
                    }}
                }}
                $synth.Speak("{full_vn}")
                """
                b64_cmd = base64.b64encode(ps_script.encode("utf-16le")).decode("ascii")
                create_no_window = 0x08000000 if os.name == "nt" else 0
                subprocess.run(
                    ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-EncodedCommand", b64_cmd],
                    creationflags=create_no_window,
                    timeout=15
                )
            except Exception:
                pass

        threading.Thread(target=_worker, daemon=True).start()


GLOBAL_VOICE_ENGINE = WindowsNativeVoiceEngine()


# ------------------------------------------------------------------------------
# 2. HÀM VẼ LOGO HỌC VIỆN AN NINH NHÂN DÂN (C500 - 1946) TỪ ẢNH 5 VÀO ẢNH 6
# ------------------------------------------------------------------------------
def draw_c500_academy_logo(canvas: tk.Canvas, cx: int, cy: int, r: int):
    canvas.create_oval(cx - r, cy - r, cx + r, cy + r, fill="#FDE047", outline="#B45309", width=2)
    r_green = int(r * 0.92)
    canvas.create_oval(cx - r_green, cy - r_green, cx + r_green, cy + r_green, fill="#006837", outline="#FDE047", width=1)
    r_red = int(r * 0.68)
    canvas.create_oval(cx - r_red, cy - r_red, cx + r_red, cy + r_red, fill="#DA251D", outline="#FDE047", width=2)

    for deg in range(0, 360, 20):
        rad = math.radians(deg)
        x_end = cx + math.cos(rad) * r_red
        y_end = cy + math.sin(rad) * r_red
        canvas.create_line(cx, cy, x_end, y_end, fill="#FACC15", width=1)

    canvas.create_line(cx, cy - int(r * 0.62), cx, cy + int(r * 0.56), fill="#FDE047", width=3)
    canvas.create_line(cx - int(r * 0.18), cy - int(r * 0.36), cx + int(r * 0.18), cy - int(r * 0.36), fill="#FDE047", width=2)

    bw, bh = int(r * 0.42), int(r * 0.28)
    canvas.create_polygon(
        cx - bw, cy - bh, cx, cy - bh + 3, cx + bw, cy - bh,
        cx + bw - 3, cy + bh, cx, cy + bh + 3, cx - bw + 3, cy + bh,
        fill="#FFFFFF", outline="#D97706", width=1
    )

    star_r = int(r * 0.24)
    star_pts = []
    for i in range(10):
        angle = math.radians(-90 + i * 36)
        rad_len = star_r if i % 2 == 0 else star_r * 0.42
        star_pts.extend([cx + math.cos(angle) * rad_len, cy + math.sin(angle) * rad_len])
    canvas.create_polygon(star_pts, fill="#FACC15", outline="#B45309", width=1)

    canvas.create_arc(cx - int(r * 0.58), cy - int(r * 0.25), cx + int(r * 0.58), cy + int(r * 0.58), start=200, extent=140, style=tk.ARC, outline="#FDE047", width=2)
    canvas.create_text(cx, cy - int(r * 0.44), text="1946", fill="#15803D", font=("Segoe UI", max(5, int(r * 0.20)), "bold"))
    canvas.create_text(cx, cy + int(r * 0.50), text="C500", fill="#FEF08A", font=("Segoe UI", max(5, int(r * 0.22)), "bold"))
    canvas.create_text(cx, cy - int(r * 0.80), text="HỌC VIỆN ANND", fill="#FDE047", font=("Segoe UI", max(5, int(r * 0.16)), "bold"))
    canvas.create_text(cx, cy + int(r * 0.80), text="★ PSA - C500 ★", fill="#FDE047", font=("Segoe UI", max(4, int(r * 0.15)), "bold"))


# ------------------------------------------------------------------------------
# 3. ENGINE BUỒNG HỎI CUNG 3D v9.1 (ĐIỀU TRA VIÊN AN NINH CHUNG & BỊ CAN 3D)
# ------------------------------------------------------------------------------
class VietnamInterrogation3DEngineV9(tk.Frame):
    def __init__(self, parent, app_ref):
        super().__init__(parent, bg="#091E3A")
        self.app = app_ref
        self._anim_job = None

        self.camera_mode = "TPV"
        self.cam_yaw = -0.18
        self.cam_pitch = 0.14
        self.cam_zoom = 0.98
        self._drag_start = None

        self.officer_style = "SUMMER_A2"
        self.colleague_present = True
        self.prosecutor_present = True
        self.guards_present = True

        self.suspect_outfit_mode = "BLUE_SHIRT_A4"
        self.suspect_mask_on = False
        self.suspect_gender = "MALE"
        self.suspect_age = 45
        self.random_offset = 0
        self.appearance = {}

        self.anim_tick = 0
        self.is_speaking = False
        self.speak_ticks_left = 0
        self.officer_speaking_ticks = 0
        self.prosecutor_speaking_ticks = 0
        self.signing_anim_ticks = 0
        self.signed_minutes_3d = False
        self.water_cup_present = False
        self.table_slam_effect = 0
        self.active_tv_evidence = None
        self.lawyer_status_note = "Hoãn sau kết thúc ĐT (K4 Đ.74 ANQG)"

        self.current_speaker_title = "HỆ THỐNG GHI ÂM, GHI HÌNH (ĐIỀU 183 BLTTHS)"
        self.current_subtitle = "Buồng hỏi cung 3D đã sẵn sàng. Bấm các nút nghiệp vụ hoặc đặt câu hỏi bên dưới để đấu trí với Bị can."

        self._build_compact_3d_controls()
        self._extract_suspect_profile_and_generate_avatar()
        self._start_animation_loop()

    def _build_compact_3d_controls(self):
        bar1 = tk.Frame(self, bg="#0F172A", pady=2, padx=4)
        bar1.pack(fill=tk.X)

        tk.Label(bar1, text="🎥 GÓC NHÌN:", font=("Segoe UI", 8, "bold"), fg="#D4AF37", bg="#0F172A").pack(side=tk.LEFT)

        self.btn_cam_fpv = tk.Button(
            bar1, text="👁 Góc nhìn 1 (ĐTV)", font=("Segoe UI", 8, "bold"),
            bg="#1E3A8A", fg="#FFFFFF", relief=tk.FLAT, padx=5, pady=1, cursor="hand2",
            command=lambda: self.set_camera_mode("FPV")
        )
        self.btn_cam_fpv.pack(side=tk.LEFT, padx=1)

        self.btn_cam_tpv = tk.Button(
            bar1, text="👮 Góc nhìn 3 (Sau vai ĐTV)", font=("Segoe UI", 8, "bold"),
            bg="#D4AF37", fg="#091E3A", relief=tk.FLAT, padx=5, pady=1, cursor="hand2",
            command=lambda: self.set_camera_mode("TPV")
        )
        self.btn_cam_tpv.pack(side=tk.LEFT, padx=1)

        self.btn_cam_ksv = tk.Button(
            bar1, text="⚖ Góc nhìn KSV", font=("Segoe UI", 8, "bold"),
            bg="#1E3A8A", fg="#FFFFFF", relief=tk.FLAT, padx=5, pady=1, cursor="hand2",
            command=lambda: self.set_camera_mode("KSV")
        )
        self.btn_cam_ksv.pack(side=tk.LEFT, padx=1)

        self.btn_cam_cctv = tk.Button(
            bar1, text="📹 Toàn cảnh (Đ.183)", font=("Segoe UI", 8, "bold"),
            bg="#1E3A8A", fg="#FFFFFF", relief=tk.FLAT, padx=5, pady=1, cursor="hand2",
            command=lambda: self.set_camera_mode("CCTV")
        )
        self.btn_cam_cctv.pack(side=tk.LEFT, padx=1)

        tk.Button(
            bar1, text="🔍 Soi mặt", font=("Segoe UI", 8, "bold"),
            bg="#065F46", fg="#FFFFFF", relief=tk.FLAT, padx=4, pady=1, cursor="hand2",
            command=self.action_zoom_face
        ).pack(side=tk.LEFT, padx=2)

        self.btn_tts = tk.Button(
            bar1, text="🔊 Giọng Tiếng Việt: BẬT", font=("Segoe UI", 8, "bold"),
            bg="#059669", fg="#FFFFFF", relief=tk.FLAT, padx=5, pady=1, cursor="hand2",
            command=self.action_toggle_tts
        )
        self.btn_tts.pack(side=tk.RIGHT, padx=1)

        self.btn_officer_model = tk.Button(
            bar1, text="🎖 Sắc phục ĐTV: Xuân Hè", font=("Segoe UI", 8, "bold"),
            bg="#15803D", fg="#FFFFFF", relief=tk.FLAT, padx=5, pady=1, cursor="hand2",
            command=self.action_toggle_officer_model
        )
        self.btn_officer_model.pack(side=tk.RIGHT, padx=1)

        self.btn_uniform = tk.Button(
            bar1, text="👕 Bị can: Áo xanh (Ảnh 4)", font=("Segoe UI", 8, "bold"),
            bg="#1D4ED8", fg="#FFFFFF", relief=tk.FLAT, padx=5, pady=1, cursor="hand2",
            command=self.action_cycle_suspect_outfit
        )
        self.btn_uniform.pack(side=tk.RIGHT, padx=1)

        self.btn_mask = tk.Button(
            bar1, text="😷 Khẩu trang: TẮT", font=("Segoe UI", 8, "bold"),
            bg="#475569", fg="#FFFFFF", relief=tk.FLAT, padx=4, pady=1, cursor="hand2",
            command=self.action_toggle_mask
        )
        self.btn_mask.pack(side=tk.RIGHT, padx=1)

        self.btn_gender = tk.Button(
            bar1, text="🚻 3D: NAM", font=("Segoe UI", 8, "bold"),
            bg="#334155", fg="#F8FAFC", relief=tk.FLAT, padx=4, pady=1, cursor="hand2",
            command=self.action_toggle_gender
        )
        self.btn_gender.pack(side=tk.RIGHT, padx=1)

        # Dòng 2: Các nút Tương tác Tố tụng Hình sự Việt Nam
        bar2 = tk.Frame(self, bg="#1E293B", pady=2, padx=4)
        bar2.pack(fill=tk.X)

        tk.Label(bar2, text="⚖ NGHIỆP VỤ:", font=("Segoe UI", 8, "bold"), fg="#38BDF8", bg="#1E293B").pack(side=tk.LEFT)

        tk.Button(
            bar2, text="1. Hỏi Căn cước (Đ.182)", font=("Segoe UI", 8, "bold"),
            bg="#0F766E", fg="#FFFFFF", relief=tk.FLAT, padx=5, pady=1, cursor="hand2",
            command=self.vn_step1_verify_identity
        ).pack(side=tk.LEFT, padx=1)

        tk.Button(
            bar2, text="2. Hỏi Thời gian, Công cụ, Đồng phạm", font=("Segoe UI", 8, "bold"),
            bg="#0284C7", fg="#FFFFFF", relief=tk.FLAT, padx=5, pady=1, cursor="hand2",
            command=self.vn_step2_ask_case_specifics
        ).pack(side=tk.LEFT, padx=1)

        tk.Button(
            bar2, text="3. ĐTV Phối hợp hỏi", font=("Segoe UI", 8, "bold"),
            bg="#0369A1", fg="#FFFFFF", relief=tk.FLAT, padx=5, pady=1, cursor="hand2",
            command=self.vn_colleague_ask_question
        ).pack(side=tk.LEFT, padx=1)

        tk.Button(
            bar2, text="4. Kiểm sát viên hỏi (Đ.183)", font=("Segoe UI", 8, "bold"),
            bg="#9A3412", fg="#FFFFFF", relief=tk.FLAT, padx=5, pady=1, cursor="hand2",
            command=self.vn_prosecutor_ask_question
        ).pack(side=tk.LEFT, padx=1)

        tk.Button(
            bar2, text="5. Luật sư (K4 Đ.74 ANQG)", font=("Segoe UI", 8, "bold"),
            bg="#4338CA", fg="#FFFFFF", relief=tk.FLAT, padx=5, pady=1, cursor="hand2",
            command=self.vn_check_defense_counsel_rule
        ).pack(side=tk.LEFT, padx=1)

        tk.Button(
            bar2, text="🥤 Rót nước", font=("Segoe UI", 8, "bold"),
            bg="#0284C7", fg="#FFFFFF", relief=tk.FLAT, padx=4, pady=1, cursor="hand2",
            command=self.action_pour_water
        ).pack(side=tk.LEFT, padx=1)

        tk.Button(
            bar2, text="✋ Đập bàn", font=("Segoe UI", 8, "bold"),
            bg="#991B1B", fg="#FFFFFF", relief=tk.FLAT, padx=4, pady=1, cursor="hand2",
            command=self.action_slam_table
        ).pack(side=tk.LEFT, padx=1)

        tk.Button(
            bar2, text="🎲 Đổi mặt BC", font=("Segoe UI", 8, "bold"),
            bg="#4F46E5", fg="#FFFFFF", relief=tk.FLAT, padx=4, pady=1, cursor="hand2",
            command=self.action_randomize_avatar
        ).pack(side=tk.LEFT, padx=1)

        tk.Button(
            bar2, text="✍ 6. Ký & Điểm chỉ Biên bản (Đ.184)", font=("Segoe UI", 8, "bold"),
            bg="#15803D", fg="#FFFFFF", relief=tk.FLAT, padx=6, pady=1, cursor="hand2",
            command=self.vn_step6_sign_and_fingerprint_minutes
        ).pack(side=tk.RIGHT, padx=2)

        self.canvas = tk.Canvas(
            self, bg="#0B132B", height=245, highlightthickness=1,
            highlightbackground="#D4AF37", cursor="fleur"
        )
        self.canvas.pack(fill=tk.BOTH, expand=True)

        self.canvas.bind("<ButtonPress-1>", self._on_mouse_down)
        self.canvas.bind("<B1-Motion>", self._on_mouse_drag)
        self.canvas.bind("<MouseWheel>", self._on_mouse_wheel)
        self.canvas.bind("<Double-Button-1>", lambda e: self.reset_camera_angles())

    def _detect_gender_and_age(self, suspect_str: str) -> tuple:
        s_upper = suspect_str.upper()
        name_part = s_upper.split("(")[0].strip()

        female_markers = [
            " THỊ ", " MAI", " LAN", " HƯƠNG", " THẢO", " TUYẾT", " NỤ", " HOA",
            " LINH", " TRANG", " NGỌC", " YẾN", " HẰNG", " NHUNG", " DUNG"
        ]
        male_markers = [
            " VĂN ", " TRỌNG ", " ĐÌNH ", " QUỐC ", " MINH ", " HOÀNG ", " ĐỨC ",
            " HỮU ", " MẠNH ", " NHẬT ", " BẢO ", " GIA ", " A SÍNH", " A TÒNG", " Y BLƯ"
        ]

        gender = "MALE"
        if any(f_kw in f" {name_part} " for f_kw in female_markers):
            gender = "FEMALE"
        if any(m_kw in f" {name_part} " for m_kw in male_markers) and " THỊ " not in f" {name_part} ":
            gender = "MALE"

        age = 42
        m_year = re.search(r"SN\s*(\d{4})", s_upper)
        if m_year:
            birth_year = int(m_year.group(1))
            age = max(20, min(75, 2026 - birth_year))

        return gender, age

    def _extract_suspect_profile_and_generate_avatar(self, force_gender=None):
        case_data = SECURITY_CRIMES_DB[self.app.current_group][self.app.current_crime]
        suspect_str = case_data.get("suspect", "BỊ CAN")
        profile_str = case_data.get("profile", "")

        detected_gender, age = self._detect_gender_and_age(suspect_str)
        self.suspect_gender = force_gender if force_gender else detected_gender
        self.suspect_age = age

        seed_val = int(hashlib.md5(f"{suspect_str}_{self.random_offset}".encode("utf-8")).hexdigest()[:8], 16)
        rng = random.Random(seed_val)

        skin_tones = ["#F5CBA7", "#F0B27A", "#E59866", "#FAD7A0"]
        hair_colors = ["#111827", "#1F2937", "#27272A"]
        if age >= 46:
            hair_colors = ["#9CA3AF", "#6B7280", "#4B5563"]

        intellectual_keywords = ["chuyên viên", "kỹ sư", "lập trình", "cán bộ", "giám đốc", "quản trị", "mật", "hối lộ"]
        is_intellectual = any(k in (suspect_str + " " + profile_str).lower() for k in intellectual_keywords)
        has_glasses = True if (is_intellectual and self.random_offset == 0) else rng.choice([True, False])

        self.appearance = {
            "skin": rng.choice(skin_tones),
            "civil_shirt": rng.choice(["#374151", "#475569", "#1E293B", "#581C87"]),
            "hair_color": rng.choice(hair_colors),
            "hair_style": rng.randint(0, 2),
            "face_width": rng.uniform(0.95, 1.06) if self.suspect_gender == "MALE" else rng.uniform(0.85, 0.93),
            "has_glasses": has_glasses,
            "has_beard": (self.suspect_gender == "MALE" and (age >= 42 or rng.random() > 0.65)),
            "suspect_code": f"BC-{seed_val % 9000 + 1000}"
        }

        g_txt = "NỮ" if self.suspect_gender == "FEMALE" else "NAM"
        self.btn_gender.config(text=f"🚻 3D: {g_txt} ({self.suspect_age}T)")

    def action_toggle_officer_model(self):
        if self.officer_style == "SUMMER_A2":
            self.officer_style = "WINTER_A3"
            self.btn_officer_model.config(text="🎖 Sắc phục ĐTV: Thu Đông Kê-pi", bg="#1E3A8A")
        else:
            self.officer_style = "SUMMER_A2"
            self.btn_officer_model.config(text="🎖 Sắc phục ĐTV: Xuân Hè", bg="#15803D")

    def action_cycle_suspect_outfit(self):
        if self.suspect_outfit_mode == "BLUE_SHIRT_A4":
            self.suspect_outfit_mode = "STRIPE_DETENTION"
            self.btn_uniform.config(text="👕 Bị can: Áo sọc tạm giam", bg="#0369A1")
        elif self.suspect_outfit_mode == "STRIPE_DETENTION":
            self.suspect_outfit_mode = "CIVIL"
            self.btn_uniform.config(text="👔 Bị can: Thường phục", bg="#475569")
        else:
            self.suspect_outfit_mode = "BLUE_SHIRT_A4"
            self.btn_uniform.config(text="👕 Bị can: Áo xanh (Ảnh 4)", bg="#1D4ED8")

    def action_toggle_mask(self):
        self.suspect_mask_on = not self.suspect_mask_on
        if self.suspect_mask_on:
            self.btn_mask.config(text="😷 Khẩu trang: BẬT", bg="#0284C7")
        else:
            self.btn_mask.config(text="😷 Khẩu trang: TẮT", bg="#475569")

    def action_toggle_tts(self):
        GLOBAL_VOICE_ENGINE.enabled = not GLOBAL_VOICE_ENGINE.enabled
        if GLOBAL_VOICE_ENGINE.enabled:
            self.btn_tts.config(text="🔊 Giọng Tiếng Việt: BẬT", bg="#059669")
            GLOBAL_VOICE_ENGINE.speak("Đã bật giọng nói tiếng Việt", is_female=False)
        else:
            GLOBAL_VOICE_ENGINE.stop_current()
            self.btn_tts.config(text="🔇 Giọng Tiếng Việt: TẮT", bg="#334155")

    def trigger_suspect_speech(self, text: str, speaker_title: str = "BỊ CAN TRẢ LỜI", **kwargs):
        clean_t = text.replace("\n", " ").strip()
        self.current_speaker_title = speaker_title
        self.current_subtitle = clean_t
        self.is_speaking = True
        self.speak_ticks_left = min(130, max(40, len(clean_t) // 2))
        GLOBAL_VOICE_ENGINE.speak(clean_t, is_female=(self.suspect_gender == "FEMALE"))

    # --------------------------------------------------------------------------
    # CÁC HÀNH ĐỘNG TỐ TỤNG VIỆT NAM TRONG BUỒNG 3D (ĐIỀU TRA VIÊN AN NINH CHUNG)
    # --------------------------------------------------------------------------
    def vn_step1_verify_identity(self):
        case_data = SECURITY_CRIMES_DB[self.app.current_group][self.app.current_crime]
        suspect_full = case_data.get("suspect", "")
        family_bg = case_data.get("family_bg", "Đã lập gia đình, nhân thân và nơi cư trú xác định rõ trong hồ sơ.")

        self.officer_speaking_ticks = 30
        q_text = (
            f"Tôi là Điều tra viên Cơ quan An ninh điều tra. "
            f"Tiến hành kiểm tra căn cước theo Điều 183 BLTTHS: Yêu cầu bị can khai rõ họ tên, năm sinh, hoàn cảnh gia đình và tình trạng sức khỏe hiện tại!"
        )
        ans_text = (
            f"Thưa đồng chí Điều tra viên, tôi tên là {suspect_full}. Hoàn cảnh gia đình: {family_bg} "
            f"Hiện tại sức khỏe và tinh thần của tôi hoàn toàn tỉnh táo, đủ điều kiện làm việc."
        )
        self.app._append_log(f"\n👮 ĐIỀU TRA VIÊN AN NINH (Kiểm tra căn cước - Đ.183 BLTTHS):\n  “{q_text}”", "officer")
        self.app._append_log(f"🗣 BỊ CAN ({suspect_full}):\n  “{ans_text}”", "suspect")
        self.trigger_suspect_speech(ans_text, speaker_title=f"BỊ CAN {suspect_full.split('(')[0].strip()}")
        self.app._record_student_action("Buồng hỏi cung 3D", "Kiểm tra căn cước bị can (Đ.183)", suspect_full, "Hợp lệ")

    def vn_step2_ask_case_specifics(self):
        case_data = SECURITY_CRIMES_DB[self.app.current_group][self.app.current_crime]
        suspect_short = case_data["suspect"].split("(")[0].strip()

        crime_time = case_data.get("crime_time", "Thực hiện vào ban đêm theo lịch trình đã thu giữ trong nhật ký điện tử.")
        tools_where = case_data.get("tools_where", "Mua sắm thiết bị và công cụ chuyên dụng phục vụ hành vi vi phạm.")
        accomplices = case_data.get("accomplices", "Móc nối với các đối tượng chỉ đạo và giúp sức trong đường dây.")
        motive_excuse = case_data.get("motive_excuse", "Thực hiện vì động cơ vụ lợi cá nhân hoặc bị lôi kéo.")

        self.officer_speaking_ticks = 35
        if hasattr(self.app, "tactical_locks"):
            self.app.tactical_locks["LOCK_TIME"] = True
            self.app.tactical_locks["LOCK_PLACE"] = True
            self.app.tactical_locks["LOCK_ACCOMPLICE"] = True
            self.app._update_locks_badge()

        q_text = (
            f"Yêu cầu bị can {suspect_short} khai rõ trước máy ghi âm, ghi hình: "
            f"(1) Thực hiện hành vi vào thời gian nào? (2) Mua công cụ ở đâu? (3) Phối hợp với những ai và vì động cơ gì?"
        )
        if self.app.resistance_score > 65:
            ans_text = f"Thưa cán bộ, về nguyên nhân: {motive_excuse} Về công cụ: {tools_where} Còn các chi tiết khác tôi xin suy nghĩ thêm!"
            tag = "suspect"
        else:
            self.app.resistance_score = max(0, self.app.resistance_score - 12)
            self.app._update_meters()
            ans_text = f"Tôi xin khai thành khẩn: Thời gian: {crime_time} Công cụ: {tools_where} Đồng phạm: {accomplices} Động cơ: {motive_excuse}"
            tag = "suspect_confess" if self.app.resistance_score <= 30 else "suspect"

        self.app._append_log(f"\n👮 ĐIỀU TRA VIÊN AN NINH (Truy vấn Thời gian, Công cụ, Đồng phạm):\n  “{q_text}”", "officer")
        self.app._append_log(f"🗣 BỊ CAN ({case_data['suspect']}):\n  “{ans_text}”", tag)
        self.trigger_suspect_speech(ans_text, speaker_title=f"BỊ CAN {suspect_short}")
        self.app.evaluate_live_session()

    def vn_colleague_ask_question(self):
        case_data = SECURITY_CRIMES_DB[self.app.current_group][self.app.current_crime]
        suspect_short = case_data["suspect"].split("(")[0].strip()
        self.officer_speaking_ticks = 30
        self.app.resistance_score = max(0, self.app.resistance_score - 9)
        if hasattr(self.app, "tactical_locks"):
            self.app.tactical_locks["LOCK_MOTIVE"] = True
            self.app._update_locks_badge()
        self.app._update_meters()

        q_col = (
            f"Tôi là Điều tra viên phối hợp tham gia hỏi cung. "
            f"Yêu cầu bị can {suspect_short} đối chiếu lại lời khai của mình với các dữ liệu điện tử thu giữ trên thiết bị: "
            f"Bị can có nhận thức được việc che giấu đồng phạm sẽ làm mất quyền hưởng tình tiết giảm nhẹ tại Điều 51 BLHS không?"
        )
        ans_col = (
            f"Thưa hai đồng chí Điều tra viên, tôi nhận thức được rồi ạ! Tôi xin hợp tác khai rõ toàn bộ số tiền đã nhận và các đối tượng liên quan."
        )
        self.app._append_log(f"\n👮 ĐIỀU TRA VIÊN PHỐI HỢP:\n  “{q_col}”", "officer")
        self.app._append_log(f"🗣 BỊ CAN ({case_data['suspect']}):\n  “{ans_col}”", "suspect")
        self.trigger_suspect_speech(ans_col, speaker_title=f"BỊ CAN {suspect_short}")
        self.app.evaluate_live_session()

    def vn_prosecutor_ask_question(self):
        case_data = SECURITY_CRIMES_DB[self.app.current_group][self.app.current_crime]
        suspect_short = case_data["suspect"].split("(")[0].strip()
        self.prosecutor_speaking_ticks = 35
        self.app.resistance_score = max(0, self.app.resistance_score - 10)
        if hasattr(self.app, "tactical_locks"):
            self.app.tactical_locks["LOCK_PURPOSE"] = True
            self.app._update_locks_badge()
        self.app._update_meters()

        ksv_q = (
            f"Tôi là Kiểm sát viên VKSND tham gia hỏi cung theo Khoản 3 Điều 183 BLTTHS. "
            f"Hỏi bị can {suspect_short}: Bị can xác nhận quá trình Điều tra viên hỏi cung có hoàn toàn khách quan, đúng pháp luật không?"
        )
        suspect_ans = (
            f"Thưa Kiểm sát viên, đồng chí Điều tra viên làm việc hoàn toàn khách quan, đúng quy định, không mớm cung hay ép cung. "
            f"Tôi xin thành khẩn nhận lỗi cố ý của mình để mong Viện kiểm sát xem xét khoan hồng!"
        )
        self.app._append_log(f"\n⚖ KIỂM SÁT VIÊN VKSND (Khoản 3 Điều 183 BLTTHS):\n  “{ksv_q}”", "officer")
        self.app._append_log(f"🗣 BỊ CAN ({case_data['suspect']}):\n  “{suspect_ans}”", "suspect_confess" if self.app.resistance_score <= 35 else "suspect")
        self.trigger_suspect_speech(suspect_ans, speaker_title=f"BỊ CAN {suspect_short} (Trả lời Kiểm sát viên)")
        self.app.evaluate_live_session()

    def vn_check_defense_counsel_rule(self):
        is_anqg = "NHÓM 1" in self.app.current_group
        if is_anqg:
            msg = (
                f"ĐẶC THÙ TỐ TỤNG AN NINH (KHOẢN 4 ĐIỀU 74 BLTTHS): Vụ án [{self.app.current_crime}] xâm phạm ANQG nên để giữ bí mật điều tra, "
                f"Viện trưởng VKS quyết định để Người bào chữa tham gia từ khi KẾT THÚC ĐIỀU TRA."
            )
            self.lawyer_status_note = "Hoãn đến khi kết thúc ĐT (K4 Đ.74 ANQG)"
        else:
            msg = "QUY ĐỊNH ĐIỀU 74 & 183 BLTTHS: Bị can đã được giải thích quyền nhờ Luật sư bào chữa và tự nguyện xin tự bào chữa."
            self.lawyer_status_note = "Bị can tự bào chữa (Đ.60, Đ.74 BLTTHS)"
        self.app._append_log(f"  [📌 {msg}]", "system")
        self.current_speaker_title = "QUY CHẾ TỐ TỤNG (ĐIỀU 74 BLTTHS)"
        self.current_subtitle = msg

    def vn_step6_sign_and_fingerprint_minutes(self):
        case_data = SECURITY_CRIMES_DB[self.app.current_group][self.app.current_crime]
        suspect_short = case_data["suspect"].split("(")[0].strip()
        self.signed_minutes_3d = True
        self.signing_anim_ticks = 60

        sign_log = (
            f"\n[✍ THỦ TỤC ĐỌC LẠI, KÝ TÊN & ĐIỂM CHỈ BIÊN BẢN - ĐIỀU 184 BLTTHS]:\n"
            f"  • Điều tra viên đã đọc lại toàn bộ Biên bản hỏi cung cho bị can {suspect_short} nghe.\n"
            f"  • Bị can {suspect_short} đã KÝ TÊN và LĂN TAY ĐIỂM CHỈ ĐỎ vào từng trang biên bản trước camera ghi âm, ghi hình."
        )
        self.app._append_log(sign_log, "suspect_confess")
        self.trigger_suspect_speech(
            f"Tôi đã nghe đọc lại toàn bộ Biên bản hỏi cung. Tôi xác nhận nội dung hoàn toàn chính xác với lời khai của tôi, tôi xin ký tên và lăn tay điểm chỉ!",
            speaker_title=f"BỊ CAN {suspect_short} (Ký & Điểm chỉ Đ.184)"
        )
        self.app.evaluate_live_session()

    def set_camera_mode(self, mode: str):
        self.camera_mode = mode
        for btn, m_code in [
            (self.btn_cam_fpv, "FPV"),
            (self.btn_cam_tpv, "TPV"),
            (self.btn_cam_ksv, "KSV"),
            (self.btn_cam_cctv, "CCTV")
        ]:
            btn.config(bg="#D4AF37" if mode == m_code else "#1E3A8A", fg="#091E3A" if mode == m_code else "#FFFFFF")

        if mode == "FPV":
            self.cam_yaw, self.cam_pitch, self.cam_zoom = 0.0, 0.05, 1.08
        elif mode == "TPV":
            self.cam_yaw, self.cam_pitch, self.cam_zoom = -0.18, 0.14, 0.98
        elif mode == "KSV":
            self.cam_yaw, self.cam_pitch, self.cam_zoom = 0.42, 0.14, 0.96
        elif mode == "CCTV":
            self.cam_yaw, self.cam_pitch, self.cam_zoom = -0.35, 0.32, 0.85

    def reset_camera_angles(self):
        self.set_camera_mode(self.camera_mode)

    def action_zoom_face(self):
        self.set_camera_mode("FPV")
        self.cam_zoom = 1.65 if self.cam_zoom < 1.4 else 1.08

    def action_pour_water(self):
        self.water_cup_present = True
        self.app.psychological_stress = max(10, self.app.psychological_stress - 12)
        self.app.resistance_score = max(0, self.app.resistance_score - 5)
        self.app._update_meters()
        self.trigger_suspect_speech("Cảm ơn đồng chí Điều tra viên đã rót nước cho tôi, tôi xin bình tĩnh khai báo toàn bộ sự thật.", speaker_title="BỊ CAN")

    def action_slam_table(self):
        self.table_slam_effect = 12
        self.app.psychological_stress = min(100, self.app.psychological_stress + 18)
        self.app.resistance_score = max(0, self.app.resistance_score - 6)
        self.app._update_meters()
        self.trigger_suspect_speech("Xin đồng chí Điều tra viên bình tĩnh! Tôi xin khai báo trung thực ngay bây giờ, không dám quanh co nữa!", speaker_title="BỊ CAN")

    def action_randomize_avatar(self):
        self.random_offset += 1
        self._extract_suspect_profile_and_generate_avatar(force_gender=self.suspect_gender)

    def action_toggle_gender(self):
        new_g = "FEMALE" if self.suspect_gender == "MALE" else "MALE"
        self._extract_suspect_profile_and_generate_avatar(force_gender=new_g)

    def _on_mouse_down(self, event):
        self._drag_start = (event.x, event.y)

    def _on_mouse_drag(self, event):
        if not self._drag_start:
            return
        dx = event.x - self._drag_start[0]
        dy = event.y - self._drag_start[1]
        self._drag_start = (event.x, event.y)
        self.cam_yaw = max(-0.90, min(0.90, self.cam_yaw + dx * 0.005))
        self.cam_pitch = max(-0.15, min(0.58, self.cam_pitch + dy * 0.004))

    def _on_mouse_wheel(self, event):
        delta = 0.1 if event.delta > 0 else -0.1
        self.cam_zoom = max(0.70, min(1.85, self.cam_zoom + delta))

    def _project_3d(self, x: float, y: float, z: float, w: int, h: int) -> tuple:
        cos_y, sin_y = math.cos(self.cam_yaw), math.sin(self.cam_yaw)
        rx = x * cos_y - z * sin_y
        rz = x * sin_y + z * cos_y

        cos_p, sin_p = math.cos(self.cam_pitch), math.sin(self.cam_pitch)
        ry = y * cos_p - rz * sin_p
        rz2 = y * sin_p + rz * cos_p

        cam_dist = 4.0 if self.camera_mode == "FPV" else (5.4 if self.camera_mode in ("TPV", "KSV") else 6.2)
        depth = max(0.8, rz2 + cam_dist)
        fov = 440.0 * self.cam_zoom
        scale = fov / depth

        shake_x = random.randint(-4, 4) if self.table_slam_effect > 0 else 0
        shake_y = random.randint(-4, 4) if self.table_slam_effect > 0 else 0

        sx = w * 0.5 + rx * scale + shake_x
        sy = h * 0.52 - ry * scale + shake_y
        return sx, sy, scale

    def _start_animation_loop(self):
        if not self.winfo_exists():
            return
        try:
            self._render_3d_scene()
        except Exception:
            pass
        self._anim_job = self.after(50, self._start_animation_loop)

    def destroy(self):
        if self._anim_job is not None:
            try:
                self.after_cancel(self._anim_job)
            except Exception:
                pass
        super().destroy()

    def _render_3d_scene(self):
        self.anim_tick += 1
        if self.speak_ticks_left > 0:
            self.speak_ticks_left -= 1
            self.is_speaking = True
        else:
            self.is_speaking = False

        if self.officer_speaking_ticks > 0:
            self.officer_speaking_ticks -= 1
        if self.prosecutor_speaking_ticks > 0:
            self.prosecutor_speaking_ticks -= 1
        if self.signing_anim_ticks > 0:
            self.signing_anim_ticks -= 1
        if self.table_slam_effect > 0:
            self.table_slam_effect -= 1

        c = self.canvas
        c.delete("all")
        w = max(620, c.winfo_width())
        h = max(230, c.winfo_height())

        self._draw_room_and_guards_a4(c, w, h)
        self._draw_suspect_3d_a4(c, w, h)
        self._draw_table_and_props_a2_a4(c, w, h)

        if self.prosecutor_present and self.camera_mode != "KSV":
            self._draw_prosecutor_3d(c, w, h)

        if self.camera_mode in ("TPV", "KSV", "CCTV"):
            self._draw_officers_3d_generic(c, w, h)
        else:
            self._draw_fpv_investigator_hands(c, w, h)

        self._draw_hud_and_dialogue(c, w, h)

    def _draw_room_and_guards_a4(self, c: tk.Canvas, w: int, h: int):
        p_tl = self._project_3d(-4.8, 2.7, 3.6, w, h)
        p_tr = self._project_3d(4.8, 2.7, 3.6, w, h)
        p_bl = self._project_3d(-4.8, -1.6, 3.6, w, h)
        p_br = self._project_3d(4.8, -1.6, 3.6, w, h)
        f_bl = self._project_3d(-5.8, -1.6, -3.2, w, h)
        f_br = self._project_3d(5.8, -1.6, -3.2, w, h)

        c.create_polygon(p_bl[0], p_bl[1], p_br[0], p_br[1], f_br[0], f_br[1], f_bl[0], f_bl[1], fill="#1E293B", outline="#334155")
        c.create_polygon(p_tl[0], p_tl[1], p_tr[0], p_tr[1], p_br[0], p_br[1], p_bl[0], p_bl[1], fill="#0F172A", outline="#1E3A8A", width=2)

        d_tl = self._project_3d(-4.1, 2.0, 3.52, w, h)
        d_br = self._project_3d(-2.3, -1.4, 3.52, w, h)
        c.create_rectangle(d_tl[0], d_tl[1], d_br[0], d_br[1], fill="#451A03", outline="#78350F", width=3)
        c.create_rectangle(d_tl[0] + 8, d_tl[1] + 10, (d_tl[0] + d_br[0]) * 0.5 - 4, d_br[1] - 10, outline="#92400E", width=1)
        c.create_rectangle((d_tl[0] + d_br[0]) * 0.5 + 4, d_tl[1] + 10, d_br[0] - 8, d_br[1] - 10, outline="#92400E", width=1)

        m_tl = self._project_3d(-1.8, 1.85, 3.52, w, h)
        m_br = self._project_3d(1.6, 0.40, 3.52, w, h)
        c.create_rectangle(m_tl[0], m_tl[1], m_br[0], m_br[1], fill="#172554", outline="#64748B", width=3)

        tv_tl = self._project_3d(1.85, 1.85, 3.48, w, h)
        tv_br = self._project_3d(4.25, 0.35, 3.48, w, h)
        tv_bg = "#022C22" if self.active_tv_evidence else "#090D16"
        c.create_rectangle(tv_tl[0], tv_tl[1], tv_br[0], tv_br[1], fill=tv_bg, outline="#38BDF8", width=2)
        tv_cx = (tv_tl[0] + tv_br[0]) * 0.5
        if self.active_tv_evidence:
            ev_code, ev_desc = self.active_tv_evidence
            c.create_text(tv_cx, tv_tl[1] + 12, text=f"🖥 VẬT CHỨNG [{ev_code}] (SHA-256)", fill="#4ADE80", font=("Consolas", 7, "bold"))
            c.create_text(tv_cx, (tv_tl[1] + tv_br[1]) * 0.55, width=max(70, int(tv_br[0] - tv_tl[0] - 10)), text=ev_desc[:95] + "...", fill="#F8FAFC", font=("Segoe UI", 6))
        else:
            c.create_text(tv_cx, (tv_tl[1] + tv_br[1]) * 0.5, text="🖥 MÀN HÌNH CHỨNG CỨ SỐ\n(Điều 107 & 183 BLTTHS)", fill="#64748B", font=("Consolas", 7))

        if self.guards_present:
            for gx_pos in (-1.95, 1.65):
                gp = self._project_3d(gx_pos, 0.25, 2.75, w, h)
                gsc = gp[2]
                c.create_polygon(
                    gp[0] - 0.32 * gsc, gp[1] + 0.65 * gsc,
                    gp[0] - 0.26 * gsc, gp[1] + 0.12 * gsc,
                    gp[0] + 0.26 * gsc, gp[1] + 0.12 * gsc,
                    gp[0] + 0.32 * gsc, gp[1] + 0.65 * gsc,
                    fill="#4D6A36", outline="#1B4332", width=1
                )
                c.create_rectangle(gp[0] - 0.25 * gsc, gp[1] + 0.11 * gsc, gp[0] - 0.10 * gsc, gp[1] + 0.16 * gsc, fill="#DC2626", outline="#FACC15")
                c.create_rectangle(gp[0] + 0.10 * gsc, gp[1] + 0.11 * gsc, gp[0] + 0.25 * gsc, gp[1] + 0.16 * gsc, fill="#DC2626", outline="#FACC15")
                c.create_oval(gp[0] - 0.15 * gsc, gp[1] - 0.14 * gsc, gp[0] + 0.15 * gsc, gp[1] + 0.12 * gsc, fill="#F5CBA7", outline="#935116")
                c.create_polygon(
                    gp[0] - 0.20 * gsc, gp[1] - 0.12 * gsc,
                    gp[0] - 0.24 * gsc, gp[1] - 0.26 * gsc,
                    gp[0] + 0.24 * gsc, gp[1] - 0.26 * gsc,
                    gp[0] + 0.20 * gsc, gp[1] - 0.12 * gsc,
                    fill="#2D3A24", outline="#111827"
                )
                c.create_rectangle(gp[0] - 0.19 * gsc, gp[1] - 0.13 * gsc, gp[0] + 0.19 * gsc, gp[1] - 0.08 * gsc, fill="#DC2626", outline="#FACC15")
                c.create_oval(gp[0] - 0.04 * gsc, gp[1] - 0.21 * gsc, gp[0] + 0.04 * gsc, gp[1] - 0.13 * gsc, fill="#FACC15", outline="#B45309")

    def _draw_suspect_3d_a4(self, c: tk.Canvas, w: int, h: int):
        res = self.app.resistance_score
        stress = self.app.psychological_stress
        ap = self.appearance

        breath_y = math.sin(self.anim_tick * 0.18) * 0.020
        nervous_x = (math.sin(self.anim_tick * 0.95) * 0.016) if stress > 65 else 0.0
        signing_bow = -0.20 if self.signing_anim_ticks > 0 else (-0.10 if res <= 30 else 0.0)

        sx, sy, sc = self._project_3d(0.0 + nervous_x, 0.34 + breath_y + signing_bow, 1.35, w, h)

        shoulder_w = (0.64 if self.suspect_gender == "MALE" else 0.50) * sc
        torso_top = sy + 0.30 * sc
        torso_bot = sy + 1.15 * sc

        if self.suspect_outfit_mode == "BLUE_SHIRT_A4":
            shirt_col = "#1D4ED8"
            collar_col = "#1E40AF"
        elif self.suspect_outfit_mode == "STRIPE_DETENTION":
            shirt_col = "#CBD5E1"
            collar_col = "#94A3B8"
        else:
            shirt_col = ap["civil_shirt"]
            collar_col = "#1E293B"

        c.create_polygon(
            sx - shoulder_w, torso_top + 0.12 * sc,
            sx - shoulder_w * 0.55, torso_top,
            sx + shoulder_w * 0.55, torso_top,
            sx + shoulder_w, torso_top + 0.12 * sc,
            sx + shoulder_w * 0.88, torso_bot,
            sx - shoulder_w * 0.88, torso_bot,
            fill=shirt_col, outline="#1E3A8A" if self.suspect_outfit_mode == "BLUE_SHIRT_A4" else "#0F172A", width=2
        )

        if self.suspect_outfit_mode == "BLUE_SHIRT_A4":
            c.create_rectangle(sx - 0.035 * sc, torso_top + 0.12 * sc, sx + 0.035 * sc, torso_bot, fill="#2563EB", outline="#1E3A8A")
            for b_idx in range(4):
                by = torso_top + (0.24 + b_idx * 0.18) * sc
                c.create_oval(sx - 0.015 * sc, by - 0.015 * sc, sx + 0.015 * sc, by + 0.015 * sc, fill="#1E3A8A", outline="#93C5FD")

            for side in (-1, 1):
                px = sx + side * 0.27 * sc
                py = torso_top + 0.36 * sc
                pw, ph = 0.14 * sc, 0.16 * sc
                c.create_rectangle(px - pw, py, px + pw, py + ph * 1.4, fill="#1E40AF", outline="#60A5FA", width=1)
                c.create_polygon(
                    px - pw, py, px + pw, py,
                    px + pw, py + ph * 0.45, px, py + ph * 0.72, px - pw, py + ph * 0.45,
                    fill="#2563EB", outline="#93C5FD", width=1
                )
                c.create_oval(px - 0.012 * sc, py + ph * 0.45, px + 0.012 * sc, py + ph * 0.58, fill="#DBEAFE", outline="")
        elif self.suspect_outfit_mode == "STRIPE_DETENTION":
            for s_idx in range(-4, 5):
                lx = sx + s_idx * 0.12 * sc
                c.create_line(lx, torso_top + 0.06 * sc, lx, torso_bot - 0.05 * sc, fill="#1D4ED8", width=max(2, int(sc * 0.03)))

        neck_w = (0.14 if self.suspect_gender == "MALE" else 0.11) * sc
        c.create_rectangle(sx - neck_w, sy + 0.14 * sc, sx + neck_w, torso_top + 0.12 * sc, fill=ap["skin"], outline="#B9770E")
        c.create_polygon(
            sx - neck_w * 1.65, torso_top - 0.02 * sc,
            sx - neck_w * 0.3, torso_top + 0.16 * sc,
            sx - neck_w * 1.25, torso_top + 0.22 * sc,
            fill=collar_col, outline="#60A5FA" if self.suspect_outfit_mode == "BLUE_SHIRT_A4" else "#334155"
        )
        c.create_polygon(
            sx + neck_w * 1.65, torso_top - 0.02 * sc,
            sx + neck_w * 0.3, torso_top + 0.16 * sc,
            sx + neck_w * 1.25, torso_top + 0.22 * sc,
            fill=collar_col, outline="#60A5FA" if self.suspect_outfit_mode == "BLUE_SHIRT_A4" else "#334155"
        )

        head_w = 0.30 * ap["face_width"] * sc
        head_h = 0.37 * sc
        if self.suspect_gender == "FEMALE":
            c.create_oval(sx - head_w * 1.26, sy - head_h * 0.95, sx + head_w * 1.26, sy + head_h * 1.30, fill=ap["hair_color"], outline="#090D16")

        c.create_oval(sx - head_w * 1.08, sy - 0.08 * sc, sx - head_w * 0.88, sy + 0.10 * sc, fill=ap["skin"], outline="#A04000")
        c.create_oval(sx + head_w * 0.88, sy - 0.08 * sc, sx + head_w * 1.08, sy + 0.10 * sc, fill=ap["skin"], outline="#A04000")

        if self.suspect_gender == "MALE":
            face_pts = [
                sx - head_w, sy - head_h * 0.65,
                sx + head_w, sy - head_h * 0.65,
                sx + head_w * 0.96, sy + head_h * 0.35,
                sx + head_w * 0.62, sy + head_h * 0.78,
                sx, sy + head_h * 0.88,
                sx - head_w * 0.62, sy + head_h * 0.78,
                sx - head_w * 0.96, sy + head_h * 0.35
            ]
            c.create_polygon(face_pts, fill=ap["skin"], outline="#935116", width=2, smooth=True)
        else:
            c.create_oval(sx - head_w, sy - head_h * 0.75, sx + head_w, sy + head_h * 0.82, fill=ap["skin"], outline="#935116", width=2)

        c.create_arc(sx - head_w * 1.05, sy - head_h * 1.05, sx + head_w * 1.05, sy + head_h * 0.18, start=0, extent=180, fill=ap["hair_color"], outline="#1F2937")

        eye_y = sy - 0.05 * sc
        eye_dx = 0.13 * sc
        is_blinking = (self.anim_tick % 60 in (0, 1))
        pupil_shift = (math.sin(self.anim_tick * 0.28) * 0.025 * sc) if (res > 65 and self.is_speaking) else 0.0

        for side in (-1, 1):
            ex = sx + side * eye_dx
            brow_tilt = (0.03 * sc * side) if res > 70 else (-0.02 * sc * side if res <= 35 else 0)
            c.create_line(ex - 0.07 * sc, eye_y - 0.08 * sc - brow_tilt, ex + 0.07 * sc, eye_y - 0.08 * sc + brow_tilt, fill="#1F2937", width=3)
            if is_blinking or res <= 25 or self.signing_anim_ticks > 0:
                c.create_line(ex - 0.055 * sc, eye_y, ex + 0.055 * sc, eye_y, fill="#1E293B", width=2)
            else:
                c.create_oval(ex - 0.055 * sc, eye_y - 0.032 * sc, ex + 0.055 * sc, eye_y + 0.032 * sc, fill="#FFFFFF", outline="#1E293B")
                c.create_oval(ex - 0.022 * sc + pupil_shift, eye_y - 0.022 * sc, ex + 0.022 * sc + pupil_shift, eye_y + 0.022 * sc, fill="#111827")

        if ap["has_glasses"]:
            for side in (-1, 1):
                ex = sx + side * eye_dx
                c.create_rectangle(ex - 0.078 * sc, eye_y - 0.048 * sc, ex + 0.078 * sc, eye_y + 0.048 * sc, outline="#1F2937", width=2)
            c.create_line(sx - 0.052 * sc, eye_y - 0.01 * sc, sx + 0.052 * sc, eye_y - 0.01 * sc, fill="#1F2937", width=2)

        mouth_y = sy + 0.17 * sc
        if self.suspect_mask_on:
            mask_move = (abs(math.sin(self.anim_tick * 0.8)) * 0.02 * sc) if self.is_speaking else 0.0
            c.create_polygon(
                sx - head_w * 0.82, sy + 0.01 * sc,
                sx, sy - 0.02 * sc,
                sx + head_w * 0.82, sy + 0.01 * sc,
                sx + head_w * 0.68, sy + 0.27 * sc + mask_move,
                sx, sy + 0.31 * sc + mask_move,
                sx - head_w * 0.68, sy + 0.27 * sc + mask_move,
                fill="#BAE6FD", outline="#F8FAFC", width=2
            )
            c.create_line(sx - head_w * 0.80, sy + 0.02 * sc, sx - head_w * 1.0, sy - 0.04 * sc, fill="#FFFFFF", width=2)
            c.create_line(sx + head_w * 0.80, sy + 0.02 * sc, sx + head_w * 1.0, sy - 0.04 * sc, fill="#FFFFFF", width=2)
            c.create_line(sx - head_w * 0.55, sy + 0.11 * sc, sx + head_w * 0.55, sy + 0.11 * sc, fill="#7DD3FC", width=1)
            c.create_line(sx - head_w * 0.50, sy + 0.18 * sc, sx + head_w * 0.50, sy + 0.18 * sc, fill="#7DD3FC", width=1)
        else:
            c.create_line(sx, eye_y + 0.01 * sc, sx - 0.02 * sc, sy + 0.08 * sc, sx + 0.02 * sc, sy + 0.08 * sc, fill="#935116", width=2)
            mouth_color = "#BE185D" if self.suspect_gender == "FEMALE" else "#7F1D1D"
            if self.is_speaking:
                open_h = abs(math.sin(self.anim_tick * 0.85)) * 0.055 * sc + 0.01 * sc
                c.create_oval(sx - 0.075 * sc, mouth_y - open_h, sx + 0.075 * sc, mouth_y + open_h, fill=mouth_color, outline="#450A0A", width=2)
                c.create_rectangle(sx - 0.045 * sc, mouth_y - open_h * 0.7, sx + 0.045 * sc, mouth_y - open_h * 0.2, fill="#F8FAFC", outline="")
            else:
                curve = -0.02 * sc if res > 70 else (0.02 * sc if res <= 30 else 0)
                c.create_line(sx - 0.075 * sc, mouth_y + curve, sx, mouth_y, sx + 0.075 * sc, mouth_y + curve, fill=mouth_color, width=3, smooth=True)

        bar_y = sy + 0.78 * sc
        wave = (math.sin(self.anim_tick * 0.5) * 0.05 * sc) if self.is_speaking else 0.0
        c.create_oval(sx - 0.22 * sc, bar_y - wave - 0.05 * sc, sx - 0.09 * sc, bar_y - wave + 0.05 * sc, fill=ap["skin"], outline="#935116", width=2)
        c.create_oval(sx + 0.09 * sc, bar_y + wave - 0.05 * sc, sx + 0.22 * sc, bar_y + wave + 0.05 * sc, fill=ap["skin"], outline="#935116", width=2)

    def _draw_table_and_props_a2_a4(self, c: tk.Canvas, w: int, h: int):
        t_fl = self._project_3d(-2.20, -0.55, -0.65, w, h)
        t_fr = self._project_3d(2.20, -0.55, -0.65, w, h)
        t_br = self._project_3d(2.20, -0.45, 0.95, w, h)
        t_bl = self._project_3d(-2.20, -0.45, 0.95, w, h)

        c.create_polygon(t_fl[0], t_fl[1], t_fr[0], t_fr[1], t_fr[0], t_fr[1] + 16, t_fl[0], t_fl[1] + 16, fill="#270E02", outline="#111827")
        c.create_polygon(t_fl[0], t_fl[1], t_fr[0], t_fr[1], t_br[0], t_br[1], t_bl[0], t_bl[1], fill="#5C2D0C", outline="#3E1E04", width=2)

        sign_p = self._project_3d(-0.32, -0.36, 0.72, w, h)
        ssc = sign_p[2]
        c.create_rectangle(sign_p[0] - 0.26 * ssc, sign_p[1] + 0.07 * ssc, sign_p[0] + 0.26 * ssc, sign_p[1] + 0.12 * ssc, fill="#1E293B", outline="#D4AF37", width=1)
        c.create_rectangle(sign_p[0] - 0.24 * ssc, sign_p[1] - 0.08 * ssc, sign_p[0] + 0.24 * ssc, sign_p[1] + 0.07 * ssc, fill="#1D4ED8", outline="#FFFFFF", width=2)
        c.create_text(sign_p[0], sign_p[1] - 0.005 * ssc, text="BỊ CAN", fill="#FFFFFF", font=("Segoe UI", max(7, int(ssc * 0.08)), "bold"))

        mic_p = self._project_3d(0.05, -0.40, 0.72, w, h)
        msc = mic_p[2]
        c.create_oval(mic_p[0] - 0.08 * msc, mic_p[1] - 0.03 * msc, mic_p[0] + 0.08 * msc, mic_p[1] + 0.04 * msc, fill="#111827", outline="#475569")
        c.create_line(mic_p[0], mic_p[1], mic_p[0] - 0.03 * msc, mic_p[1] - 0.28 * msc, mic_p[0] - 0.01 * msc, mic_p[1] - 0.42 * msc, fill="#111827", width=3, smooth=True)
        c.create_oval(mic_p[0] - 0.035 * msc, mic_p[1] - 0.46 * msc, mic_p[0] + 0.015 * msc, mic_p[1] - 0.39 * msc, fill="#1F2937", outline="#EF4444")

        bag_p = self._project_3d(-0.88, -0.40, -0.15, w, h)
        bg_sc = bag_p[2]
        c.create_rectangle(bag_p[0] - 0.28 * bg_sc, bag_p[1] - 0.22 * bg_sc, bag_p[0] + 0.28 * bg_sc, bag_p[1] + 0.04 * bg_sc, fill="#111827", outline="#374151", width=2)
        c.create_arc(bag_p[0] - 0.12 * bg_sc, bag_p[1] - 0.32 * bg_sc, bag_p[0] + 0.12 * bg_sc, bag_p[1] - 0.16 * bg_sc, start=0, extent=180, style=tk.ARC, outline="#111827", width=3)
        c.create_polygon(
            bag_p[0] - 0.22 * bg_sc, bag_p[1] + 0.06 * bg_sc,
            bag_p[0] + 0.22 * bg_sc, bag_p[1] + 0.06 * bg_sc,
            bag_p[0] + 0.19 * bg_sc, bag_p[1] - 0.15 * bg_sc,
            bag_p[0] - 0.19 * bg_sc, bag_p[1] - 0.15 * bg_sc,
            fill="#1F2937", outline="#38BDF8", width=1
        )

        cam_p = self._project_3d(1.55, 0.22, 0.45, w, h)
        csc = cam_p[2]
        c.create_line(cam_p[0], cam_p[1], cam_p[0] - 0.22 * csc, cam_p[1] + 0.95 * csc, fill="#111827", width=4)
        c.create_line(cam_p[0], cam_p[1], cam_p[0] + 0.22 * csc, cam_p[1] + 0.95 * csc, fill="#111827", width=4)
        c.create_line(cam_p[0], cam_p[1], cam_p[0], cam_p[1] + 1.02 * csc, fill="#111827", width=4)
        c.create_rectangle(cam_p[0] - 0.14 * csc, cam_p[1] - 0.08 * csc, cam_p[0] + 0.14 * csc, cam_p[1] + 0.02 * csc, fill="#CBD5E1", outline="#475569", width=1)
        c.create_polygon(
            cam_p[0] - 0.10 * csc, cam_p[1] - 0.08 * csc,
            cam_p[0] - 0.08 * csc, cam_p[1] - 0.30 * csc,
            cam_p[0] + 0.08 * csc, cam_p[1] - 0.30 * csc,
            cam_p[0] + 0.10 * csc, cam_p[1] - 0.08 * csc,
            fill="#E2E8F0", outline="#64748B", width=2
        )
        c.create_oval(cam_p[0] - 0.04 * csc, cam_p[1] - 0.22 * csc, cam_p[0] + 0.04 * csc, cam_p[1] - 0.14 * csc, fill="#0F172A", outline="#38BDF8")
        if (self.anim_tick // 8) % 2 == 0:
            c.create_oval(cam_p[0] + 0.05 * csc, cam_p[1] - 0.27 * csc, cam_p[0] + 0.08 * csc, cam_p[1] - 0.24 * csc, fill="#EF4444", outline="")

        for idx, ev_code in enumerate(sorted(self.app.presented_evidences)):
            col = idx % 5
            row = idx // 5
            ep = self._project_3d(0.32 + col * 0.22, -0.46, 0.35 - row * 0.22, w, h)
            esc = ep[2]
            c.create_rectangle(ep[0] - 0.09 * esc, ep[1] - 0.05 * esc, ep[0] + 0.09 * esc, ep[1] + 0.05 * esc, fill="#FEF08A", outline="#B45309")
            c.create_text(ep[0], ep[1], text=ev_code, fill="#991B1B", font=("Consolas", max(5, int(esc * 0.045)), "bold"))

        if self.signed_minutes_3d:
            bb_p = self._project_3d(0.0, -0.45, 0.38, w, h)
            bsc = bb_p[2]
            c.create_rectangle(bb_p[0] - 0.18 * bsc, bb_p[1] - 0.06 * bsc, bb_p[0] + 0.18 * bsc, bb_p[1] + 0.06 * bsc, fill="#FFFFFF", outline="#1D4ED8")
            c.create_oval(bb_p[0] + 0.06 * bsc, bb_p[1] - 0.02 * bsc, bb_p[0] + 0.13 * bsc, bb_p[1] + 0.04 * bsc, fill="#DC2626", outline="")

        if self.water_cup_present:
            cp = self._project_3d(0.35, -0.43, 0.65, w, h)
            csc = cp[2]
            c.create_rectangle(cp[0] - 0.045 * csc, cp[1] - 0.12 * csc, cp[0] + 0.045 * csc, cp[1], fill="#BAE6FD", outline="#0284C7", width=2)

    def _draw_officers_3d_generic(self, c: tk.Canvas, w: int, h: int):
        """Vẽ mô hình 3D Điều tra viên chính & Điều tra viên phối hợp (Không gắn tên riêng)."""
        if self.colleague_present:
            cx, cy, csc = self._project_3d(0.78, -0.06, -1.25, w, h)
            c.create_polygon(
                cx - 0.44 * csc, cy + 0.85 * csc,
                cx - 0.36 * csc, cy + 0.18 * csc,
                cx + 0.36 * csc, cy + 0.18 * csc,
                cx + 0.44 * csc, cy + 0.85 * csc,
                fill="#6B7F4E", outline="#3A4D28", width=2
            )
            c.create_rectangle(cx - 0.34 * csc, cy + 0.16 * csc, cx - 0.14 * csc, cy + 0.22 * csc, fill="#DC2626", outline="#FACC15")
            c.create_rectangle(cx + 0.14 * csc, cy + 0.16 * csc, cx + 0.34 * csc, cy + 0.22 * csc, fill="#DC2626", outline="#FACC15")
            c.create_oval(cx - 0.19 * csc, cy - 0.22 * csc, cx + 0.19 * csc, cy + 0.14 * csc, fill="#F5CBA7", outline="#935116")
            c.create_arc(cx - 0.20 * csc, cy - 0.24 * csc, cx + 0.20 * csc, cy + 0.08 * csc, start=10, extent=160, fill="#111827")
            c.create_line(cx - 0.20 * csc, cy - 0.04 * csc, cx + 0.20 * csc, cy - 0.04 * csc, fill="#000000", width=2)
            c.create_line(cx - 0.36 * csc, cy + 0.32 * csc, cx - 0.52 * csc, cy + 0.18 * csc, fill="#F5CBA7", width=max(5, int(0.10 * csc)), capstyle=tk.ROUND)
            c.create_oval(cx - 0.48 * csc, cy + 0.20 * csc, cx - 0.41 * csc, cy + 0.26 * csc, fill="#111827", outline="#D4AF37")
            c.create_text(cx, cy + 0.42 * csc, text="ĐTV PHỐI HỢP", fill="#E2E8F0", font=("Segoe UI", max(5, int(csc * 0.05)), "bold"))

        ox, oy, osc = self._project_3d(-0.22, -0.06, -1.30, w, h)
        is_winter = (self.officer_style == "WINTER_A3")
        coat_color = "#2D3A24" if is_winter else "#6B7F4E"
        outline_col = "#141E0E" if is_winter else "#3A4D28"

        c.create_polygon(
            ox - 0.52 * osc, oy + 0.92 * osc,
            ox - 0.44 * osc, oy + 0.18 * osc,
            ox + 0.44 * osc, oy + 0.18 * osc,
            ox + 0.52 * osc, oy + 0.92 * osc,
            fill=coat_color, outline=outline_col, width=2
        )

        if is_winter:
            c.create_polygon(ox - 0.12 * osc, oy + 0.18 * osc, ox + 0.12 * osc, oy + 0.18 * osc, ox, oy + 0.46 * osc, fill="#FFFFFF", outline="#CBD5E1")
            c.create_polygon(ox - 0.035 * osc, oy + 0.20 * osc, ox + 0.035 * osc, oy + 0.20 * osc, ox + 0.045 * osc, oy + 0.45 * osc, ox, oy + 0.52 * osc, ox - 0.045 * osc, oy + 0.45 * osc, fill="#111827")
        else:
            c.create_rectangle(ox - 0.32 * osc, oy + 0.34 * osc, ox - 0.10 * osc, oy + 0.54 * osc, fill="#5F7343", outline="#3A4D28")
            c.create_rectangle(ox + 0.10 * osc, oy + 0.34 * osc, ox + 0.32 * osc, oy + 0.54 * osc, fill="#5F7343", outline="#3A4D28")
            c.create_line(ox + 0.15 * osc, oy + 0.30 * osc, ox + 0.15 * osc, oy + 0.40 * osc, fill="#1D4ED8", width=3)

        for side in (-1, 1):
            sx1 = ox + side * 0.16 * osc
            sx2 = ox + side * 0.42 * osc
            c.create_rectangle(min(sx1, sx2), oy + 0.16 * osc, max(sx1, sx2), oy + 0.24 * osc, fill="#DC2626", outline="#FACC15", width=2)
            c.create_line(sx1, oy + 0.20 * osc, sx2, oy + 0.20 * osc, fill="#FACC15", width=2)
            c.create_oval((sx1 + sx2) * 0.5 - 0.05 * osc, oy + 0.18 * osc, (sx1 + sx2) * 0.5 - 0.01 * osc, oy + 0.22 * osc, fill="#FEF08A", outline="")
            c.create_oval((sx1 + sx2) * 0.5 + 0.01 * osc, oy + 0.18 * osc, (sx1 + sx2) * 0.5 + 0.05 * osc, oy + 0.22 * osc, fill="#FEF08A", outline="")

        c.create_rectangle(ox - 0.16 * osc, oy + 0.20 * osc, ox - 0.09 * osc, oy + 0.28 * osc, fill="#DC2626", outline="#FACC15")
        c.create_rectangle(ox + 0.09 * osc, oy + 0.20 * osc, ox + 0.16 * osc, oy + 0.28 * osc, fill="#DC2626", outline="#FACC15")

        c.create_rectangle(ox - 0.36 * osc, oy + 0.26 * osc, ox - 0.08 * osc, oy + 0.34 * osc, fill="#0284C7", outline="#FACC15", width=1)
        c.create_text(ox - 0.22 * osc, oy + 0.30 * osc, text="ĐIỀU TRA VIÊN ANĐT", fill="#FFFFFF", font=("Segoe UI", max(5, int(osc * 0.038)), "bold"))

        c.create_oval(ox - 0.21 * osc, oy - 0.24 * osc, ox + 0.21 * osc, oy + 0.16 * osc, fill="#F5CBA7", outline="#935116")
        if is_winter:
            c.create_polygon(
                ox - 0.26 * osc, oy - 0.10 * osc,
                ox - 0.32 * osc, oy - 0.34 * osc,
                ox, oy - 0.42 * osc,
                ox + 0.32 * osc, oy - 0.34 * osc,
                ox + 0.26 * osc, oy - 0.10 * osc,
                fill="#26331D", outline="#111827", width=2
            )
            c.create_line(ox - 0.25 * osc, oy - 0.12 * osc, ox + 0.25 * osc, oy - 0.12 * osc, fill="#FACC15", width=3)
            c.create_oval(ox - 0.07 * osc, oy - 0.32 * osc, ox + 0.07 * osc, oy - 0.18 * osc, fill="#DC2626", outline="#FACC15", width=2)
            c.create_text(ox, oy - 0.25 * osc, text="★", fill="#FEF08A", font=("Segoe UI", max(5, int(osc * 0.05)), "bold"))
        else:
            c.create_arc(ox - 0.22 * osc, oy - 0.27 * osc, ox + 0.22 * osc, oy + 0.10 * osc, start=15, extent=155, fill="#111827", outline="#000000")

        arm_lift = -0.10 * osc if self.officer_speaking_ticks > 0 else 0.0
        c.create_line(ox + 0.42 * osc, oy + 0.32 * osc, ox + 0.66 * osc, oy + 0.14 * osc + arm_lift, fill=coat_color if is_winter else "#F5CBA7", width=max(6, int(0.12 * osc)), capstyle=tk.ROUND)

        c.create_rectangle(ox - 0.42 * osc, oy + 0.58 * osc, ox + 0.42 * osc, oy + 0.72 * osc, fill="#091E3A", outline="#D4AF37")
        c.create_text(ox, oy + 0.65 * osc, text="ĐIỀU TRA VIÊN AN NINH", fill="#FDE047", font=("Segoe UI", max(6, int(osc * 0.05)), "bold"))

    def _draw_prosecutor_3d(self, c: tk.Canvas, w: int, h: int):
        kx, ky, ksc = self._project_3d(-1.55, 0.15, 0.15, w, h)
        c.create_polygon(
            kx - 0.36 * ksc, ky + 0.72 * ksc,
            kx - 0.30 * ksc, ky + 0.18 * ksc,
            kx + 0.30 * ksc, ky + 0.18 * ksc,
            kx + 0.36 * ksc, ky + 0.72 * ksc,
            fill="#38BDF8", outline="#0284C7", width=2
        )
        c.create_rectangle(kx - 0.28 * ksc, ky + 0.16 * ksc, kx - 0.12 * ksc, ky + 0.22 * ksc, fill="#DC2626", outline="#D4AF37")
        c.create_rectangle(kx + 0.12 * ksc, ky + 0.16 * ksc, kx + 0.28 * ksc, ky + 0.22 * ksc, fill="#DC2626", outline="#D4AF37")
        c.create_oval(kx - 0.18 * ksc, ky - 0.20 * ksc, kx + 0.18 * ksc, ky + 0.14 * ksc, fill="#F5CBA7", outline="#935116")
        c.create_arc(kx - 0.19 * ksc, ky - 0.22 * ksc, kx + 0.19 * ksc, ky + 0.08 * ksc, start=0, extent=180, fill="#111827")
        c.create_text(kx, ky - 0.28 * ksc, text="KIỂM SÁT VIÊN (Đ.183)", fill="#38BDF8", font=("Segoe UI", max(5, int(ksc * 0.05)), "bold"))

    def _draw_fpv_investigator_hands(self, c: tk.Canvas, w: int, h: int):
        c.create_polygon(w * 0.62, h - 85, w * 0.92, h - 90, w * 0.96, h - 56, w * 0.58, h - 56, fill="#F8FAFC", outline="#94A3B8", width=2)
        c.create_text(w * 0.77, h - 72, text="BIÊN BẢN HỎI CUNG BỊ CAN (MẪU 178-BCA)", fill="#091E3A", font=("Segoe UI", 7, "bold"))

    def _draw_hud_and_dialogue(self, c: tk.Canvas, w: int, h: int):
        c.create_rectangle(8, 6, 355, 50, fill="#091E3A", outline="#1E3A8A", width=1)
        rec_on = self.app.recording_announced
        dot_col = "#EF4444" if (self.anim_tick // 8) % 2 == 0 else "#7F1D1D"
        c.create_oval(15, 11, 25, 21, fill=dot_col if rec_on else "#64748B", outline="")
        c.create_text(30, 16, anchor=tk.W, text=f"GHI ÂM & GHI HÌNH (Đ.183 BLTTHS) | CAM: {self.camera_mode}", fill="#F8FAFC", font=("Consolas", 8, "bold"))

        c.create_text(15, 35, anchor=tk.W, text="Audio:", fill="#38BDF8", font=("Consolas", 7))
        active_voice = self.is_speaking or self.officer_speaking_ticks > 0 or self.prosecutor_speaking_ticks > 0
        for b_i in range(26):
            bx = 60 + b_i * 9
            amp = random.randint(3, 11) if active_voice else 2
            c.create_line(bx, 35 - amp, bx, 35 + amp, fill="#4ADE80" if active_voice else "#334155", width=3)

        bpm = 72 + int(self.app.psychological_stress * 0.65)
        bpm_col = "#EF4444" if bpm >= 110 else ("#F59E0B" if bpm >= 90 else "#34D399")
        c.create_rectangle(w - 310, 6, w - 8, 52, fill="#091E3A", outline="#D4AF37", width=1)
        proc_ok = "✔ Đ.60 & Đ.183" if self.app.procedure_explained else "⏳ Chưa Đ.60"
        sign_ok = "✔ Đã ký Đ.184" if self.signed_minutes_3d else "⏳ Chưa ký Đ.184"
        c.create_text(w - 158, 17, text=f"⚖ Tố tụng: {proc_ok} | {sign_ok}", fill="#FDE047", font=("Segoe UI", 8, "bold"))
        c.create_text(w - 158, 32, text=f"❤ Nhịp tim BC: {bpm} BPM | Ngoan cố: {self.app.resistance_score}%", fill=bpm_col, font=("Consolas", 8, "bold"))
        c.create_text(w - 158, 44, text=f"Luật sư: {self.lawyer_status_note[:32]}", fill="#93C5FD", font=("Segoe UI", 7))

        box_top = h - 54
        c.create_rectangle(8, box_top, w - 8, h - 4, fill="#091E3A", outline="#D4AF37", width=2)
        tag_color = "#4ADE80" if self.app.resistance_score <= 30 else "#FCA5A5"
        c.create_text(18, box_top + 11, anchor=tk.W, text=f"🗣 {self.current_speaker_title}:", fill=tag_color, font=("Segoe UI", 8, "bold"))
        c.create_text(
            18, box_top + 25, anchor=tk.NW, width=w - 36,
            text=f"“{self.current_subtitle[:230]}{'...' if len(self.current_subtitle) > 230 else ''}”",
            fill="#FFFFFF", font=("Segoe UI", 8, "italic")
        )


# ==============================================================================
# 4. GẮN LOGO HỌC VIỆN ANND (ẢNH 5 VÀO ẢNH 6) & BỐ CỤC GỌN GÀNG
# ==============================================================================
def _v9_upgrade_banner_and_author(self):
    try:
        top_widgets = self.winfo_children()
        if not top_widgets:
            return
        banner = top_widgets[0]

        if not hasattr(self, "logo_c500_canvas"):
            self.logo_c500_canvas = tk.Canvas(banner, width=62, height=62, bg="#091E3A", highlightthickness=0)
            self.logo_c500_canvas.pack(side=tk.LEFT, padx=(4, 10), pady=2, before=banner.winfo_children()[0])
            draw_c500_academy_logo(self.logo_c500_canvas, 31, 31, 28)

        for w_child in self.winfo_children():
            if isinstance(w_child, tk.Frame) and w_child != banner:
                for sub in w_child.winfo_children():
                    if isinstance(sub, tk.Label) and "Phan Hải Long" in sub.cget("text"):
                        sub.config(
                            text="★ Tác giả thiết kế: Trung úy Phan Hải Long - Khoa An ninh điều tra, Học viện An ninh nhân dân (C500)",
                            fg="#FDE047",
                            font=("Segoe UI", 9, "bold")
                        )
    except Exception:
        pass


def _v9_init_tab_interrogate(self):
    _hardcore_init_tab_interrogate(self)
    _v9_upgrade_banner_and_author(self)

    try:
        log_container = getattr(self.txt_interrogation_log, "frame", self.txt_interrogation_log)
        chat_box = log_container.master

        ctrl_box = self.ent_question.master.master
        ctrl_box.pack_forget()
        chat_box.pack_forget()

        ctrl_box.pack(side=tk.BOTTOM, fill=tk.X, pady=(2, 0))
        chat_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 2))

        input_row = self.ent_question.master
        for child in input_row.winfo_children():
            if isinstance(child, tk.Label):
                child.config(text="Câu hỏi của ĐTV:", font=("Segoe UI", 9, "bold"), fg="#091E3A")
            elif isinstance(child, ttk.Button):
                txt_b = child.cget("text")
                if "Đặt câu hỏi" in txt_b:
                    child.config(text="🎙 Đặt câu hỏi cho Bị can AI")
                elif "Làm mới" in txt_b or "Khởi tạo" in txt_b:
                    child.config(text="🔄 Khởi tạo lại ca hỏi cung")

        sample_row = self.cmb_sample_questions.master
        has_4000_btn = any(
            isinstance(ch, tk.Button) and "4.000" in ch.cget("text")
            for ch in sample_row.winfo_children()
        )
        if not has_4000_btn:
            tk.Button(
                sample_row,
                text="📚 Mở Kho 4.000 Câu hỏi & Từ khóa (25 Chủ đề)",
                font=("Segoe UI", 8, "bold"),
                bg="#D4AF37",
                fg="#091E3A",
                padx=8,
                pady=2,
                cursor="hand2",
                command=lambda: QuestionBank4000Dialog(self)
            ).pack(side=tk.RIGHT, padx=4)

        self.txt_interrogation_log.configure(height=5, font=("Segoe UI", 9))
        log_container.pack_forget()
        log_container.pack(side=tk.BOTTOM, fill=tk.X, expand=False, pady=(2, 0))

        if hasattr(self, "viewport_3d") and self.viewport_3d is not None:
            try:
                self.viewport_3d.destroy()
            except Exception:
                pass

        self.viewport_3d = VietnamInterrogation3DEngineV9(chat_box, self)
        self.viewport_3d.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 2))
    except Exception as exc:
        print("Cảnh báo bố cục v9.1:", exc)


def _v9_load_selected_case(self, reset_log=True):
    _hardcore_load_case(self, reset_log=reset_log)
    if hasattr(self, "viewport_3d") and self.viewport_3d is not None:
        try:
            self.viewport_3d.random_offset = 0
            self.viewport_3d.water_cup_present = False
            self.viewport_3d.signed_minutes_3d = False
            self.viewport_3d.active_tv_evidence = None
            self.viewport_3d.lawyer_status_note = (
                "Hoãn sau kết thúc ĐT (K4 Đ.74 ANQG)" if "NHÓM 1" in self.current_group else "Theo Đ.74, Đ.183 BLTTHS"
            )
            self.viewport_3d._extract_suspect_profile_and_generate_avatar()
            case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
            self.viewport_3d.current_speaker_title = f"BỊ CAN {case_data['suspect'].split('(')[0].strip()}"
            self.viewport_3d.current_subtitle = (
                f"Tôi là {case_data['suspect']}. Tôi đang ngồi tại buồng hỏi cung chờ làm việc với Điều tra viên Cơ quan An ninh điều tra."
            )
        except Exception:
            pass


def _v9_process_turn(self, question: str, preset_tag: str = "CUSTOM"):
    if hasattr(self, "viewport_3d") and self.viewport_3d is not None:
        self.viewport_3d.officer_speaking_ticks = 25
    prev_violations = self.leading_question_violations
    _hardcore_process_turn(self, question, preset_tag=preset_tag)

    if hasattr(self, "viewport_3d") and self.viewport_3d is not None:
        if self.leading_question_violations > prev_violations and self.viewport_3d.prosecutor_present:
            self._append_log(
                "  [⚖ KIỂM SÁT VIÊN VKSND NHẮC NHỞ TẠI CHỖ (Đ.183 BLTTHS)]: Đề nghị Điều tra viên không đặt câu hỏi mang tính chất gợi cung, mớm cung!",
                "audit_warn"
            )
    self._v9_sync_reply_to_3d()


def _v9_present_evidence(self, ev_code: str):
    _hardcore_present_evidence(self, ev_code)
    if hasattr(self, "viewport_3d") and self.viewport_3d is not None and ev_code in self.presented_evidences:
        case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
        ev_dict = dict(case_data.get("evidences", []))
        self.viewport_3d.active_tv_evidence = (ev_code, ev_dict.get(ev_code, ""))
    self._v9_sync_reply_to_3d()


def _v9_sync_reply_to_3d(self):
    if not hasattr(self, "viewport_3d") or self.viewport_3d is None:
        return
    try:
        full_log = self.txt_interrogation_log.get("1.0", tk.END).strip()
        quotes = re.findall(r"“([^”]+)”", full_log)
        if quotes:
            case_data = SECURITY_CRIMES_DB[self.current_group][self.current_crime]
            suspect_short = case_data["suspect"].split("(")[0].strip()
            self.viewport_3d.trigger_suspect_speech(quotes[-1], speaker_title=f"BỊ CAN {suspect_short}")
    except Exception:
        pass


C500InvestigationSimulatorV5._init_tab_interrogate = _v9_init_tab_interrogate
C500InvestigationSimulatorV5._load_selected_case_data = _v9_load_selected_case
C500InvestigationSimulatorV5._process_interrogation_turn = _v9_process_turn
C500InvestigationSimulatorV5.present_evidence_to_ai = _v9_present_evidence
C500InvestigationSimulatorV5._v9_sync_reply_to_3d = _v9_sync_reply_to_3d

if __name__ == "__main__":
    try:
        app = C500InvestigationSimulatorV5()
        app.mainloop()
    except Exception:
        err_detail = traceback.format_exc()
        print(err_detail)
        try:
            messagebox.showerror("Cảnh báo lỗi khởi chạy", err_detail)
        except Exception:
            input("\nNhấn phím Enter để đóng cửa sổ...")