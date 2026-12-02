// =========================================================================
// FORMATWORD PRO - BỘ SOÁT CHÍNH TẢ TIẾNG VIỆT (OFFLINE & OFFICE.JS)
// =========================================================================

(function () {
  "use strict";
  const globalTarget = typeof window !== "undefined" ? window : globalThis;

  // Danh sách các vần tiếng Việt chuẩn (không dấu)
  const VALID_VIET_RIMES = new Set([
    "a", "ac", "ach", "ai", "am", "an", "ang", "anh", "ao", "ap", "at", "au", "ay",
    "ăc", "ăm", "ăn", "ăng", "ăp", "ăt",
    "âc", "âm", "ân", "âng", "âp", "ât", "âu", "ây",
    "e", "ec", "em", "en", "eng", "eo", "ep", "et",
    "ê", "êch", "êm", "ên", "êng", "ênh", "êp", "êt", "êu",
    "i", "ia", "ich", "iêc", "iêm", "iên", "iêng", "iêp", "iêt", "iêu", "im", "in", "inh", "ip", "it", "iu",
    "o", "oa", "oac", "oach", "oai", "oan", "oang", "oanh", "oao", "oap", "oat", "oau", "oay",
    "oăc", "oăm", "oăn", "oăng", "oăp", "oăt",
    "oe", "oen", "oeo", "oet",
    "oi", "om", "on", "ong", "op", "ot",
    "ô", "ôc", "ôi", "ôm", "ôn", "ông", "ôp", "ôt",
    "ơ", "ơi", "ơm", "ơn", "ơp", "ơt",
    "u", "ua", "uân", "uâng", "uât", "uây", "uc", "uê", "uêch", "uên", "uêt", "uêu",
    "ui", "um", "un", "ung", "uôc", "uôi", "uôm", "uôn", "uông", "uôt",
    "uơ", "up", "ut", "uy", "uya", "uych", "uyên", "uyêt", "uynh", "uyp", "uyt", "uyu",
    "ư", "ưa", "ưc", "ưi", "ưm", "ưn", "ưng", "ươc", "ươi", "ươm", "ươn", "ương", "ươp", "ươt", "ươu", "ưt", "ưu",
    "y", "yêm", "yên", "yêng", "yêt", "yêu", "ynh", "yp", "yt"
  ]);

  const VALID_ONSETS = new Set([
    "", "b", "c", "ch", "d", "đ", "g", "gh", "gi", "h", "k", "kh", "l", "m",
    "n", "ng", "ngh", "nh", "p", "ph", "qu", "r", "s", "t", "th", "tr", "v", "x"
  ]);

  // Bảng ánh xạ nguyên âm có dấu -> { base, tone (0: ngang, 1: huyền, 2: sắc, 3: hỏi, 4: ngã, 5: nặng) }
  const VOWEL_TONE_GROUPS = [
    ["a", "à", "á", "ả", "ã", "ạ"],
    ["ă", "ằ", "ắ", "ẳ", "ẵ", "ặ"],
    ["â", "ầ", "ấ", "ẩ", "ẫ", "ậ"],
    ["e", "è", "é", "ẻ", "ẽ", "ẹ"],
    ["ê", "ề", "ế", "ể", "ễ", "ệ"],
    ["i", "ì", "í", "ỉ", "ĩ", "ị"],
    ["o", "ò", "ó", "ỏ", "õ", "ọ"],
    ["ô", "ồ", "ố", "ổ", "ỗ", "ộ"],
    ["ơ", "ờ", "ớ", "ở", "ỡ", "ợ"],
    ["u", "ù", "ú", "ủ", "ũ", "ụ"],
    ["ư", "ừ", "ứ", "ử", "ữ", "ự"],
    ["y", "ỳ", "ý", "ỷ", "ỹ", "ỵ"]
  ];

  const CHAR_TO_BASE_TONE = {};
  const BASE_TO_TONED = {};
  for (const row of VOWEL_TONE_GROUPS) {
    BASE_TO_TONED[row[0]] = row;
    for (let t = 0; t < 6; t++) {
      CHAR_TO_BASE_TONE[row[t]] = { base: row[0], tone: t };
    }
  }

  const VIET_DIACRITIC_RE = /[àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ]/i;

  // Các cụm từ tiếng Việt hay viết sai trong văn bản hành chính, báo cáo, luận văn
  // wrongIdx: chỉ số từ bị lỗi trong cụm (0-based) để hiển thị gọn ở cột "Từ lỗi" | "Gợi ý"
  const CONFUSABLE_PHRASES = [
    // Nhóm s / x
    { wrong: "sử lý", right: "xử lý", wrongWord: "sử", rightWord: "xử" },
    { wrong: "xử dụng", right: "sử dụng", wrongWord: "xử", rightWord: "sử" },
    { wrong: "sử phạt", right: "xử phạt", wrongWord: "sử", rightWord: "xử" },
    { wrong: "sử trí", right: "xử trí", wrongWord: "sử", rightWord: "xử" },
    { wrong: "bổ xung", right: "bổ sung", wrongWord: "xung", rightWord: "sung" },
    { wrong: "năng xuất", right: "năng suất", wrongWord: "xuất", rightWord: "suất" },
    { wrong: "hiệu xuất", right: "hiệu suất", wrongWord: "xuất", rightWord: "suất" },
    { wrong: "xác xuất", right: "xác suất", wrongWord: "xuất", rightWord: "suất" },
    { wrong: "tần xuất", right: "tần suất", wrongWord: "xuất", rightWord: "suất" },
    { wrong: "lãi xuất", right: "lãi suất", wrongWord: "xuất", rightWord: "suất" },
    { wrong: "thuế xuất", right: "thuế suất", wrongWord: "xuất", rightWord: "suất" },
    { wrong: "công xuất", right: "công suất", wrongWord: "xuất", rightWord: "suất" },
    { wrong: "tỷ xuất", right: "tỷ suất", wrongWord: "xuất", rightWord: "suất" },
    { wrong: "suất sắc", right: "xuất sắc", wrongWord: "suất", rightWord: "xuất" },
    { wrong: "sản suất", right: "sản xuất", wrongWord: "suất", rightWord: "xuất" },
    { wrong: "đề suất", right: "đề xuất", wrongWord: "suất", rightWord: "xuất" },
    { wrong: "đột suất", right: "đột xuất", wrongWord: "suất", rightWord: "xuất" },
    { wrong: "suất bản", right: "xuất bản", wrongWord: "suất", rightWord: "xuất" },
    { wrong: "suất khẩu", right: "xuất khẩu", wrongWord: "suất", rightWord: "xuất" },
    { wrong: "sơ xuất", right: "sơ suất", wrongWord: "xuất", rightWord: "suất" },
    { wrong: "sát nhập", right: "sáp nhập", wrongWord: "sát", rightWord: "sáp" },
    { wrong: "xát nhập", right: "sáp nhập", wrongWord: "xát", rightWord: "sáp" },
    { wrong: "sáng lạng", right: "xán lạn", wrongWord: "sáng lạng", rightWord: "xán lạn" },
    { wrong: "sáng xuốt", right: "sáng suốt", wrongWord: "xuốt", rightWord: "suốt" },
    { wrong: "xuyên xuốt", right: "xuyên suốt", wrongWord: "xuốt", rightWord: "suốt" },
    { wrong: "xúc tích", right: "súc tích", wrongWord: "xúc", rightWord: "súc" },
    { wrong: "suông sẻ", right: "suôn sẻ", wrongWord: "suông", rightWord: "suôn" },
    { wrong: "xuôn sẻ", right: "suôn sẻ", wrongWord: "xuôn", rightWord: "suôn" },
    { wrong: "xuôn xẻ", right: "suôn sẻ", wrongWord: "xuôn xẻ", rightWord: "suôn sẻ" },
    { wrong: "bức súc", right: "bức xúc", wrongWord: "súc", rightWord: "xúc" },
    { wrong: "cảm súc", right: "cảm xúc", wrongWord: "súc", rightWord: "xúc" },
    { wrong: "tiếp súc", right: "tiếp xúc", wrongWord: "súc", rightWord: "xúc" },
    { wrong: "nhận sét", right: "nhận xét", wrongWord: "sét", rightWord: "xét" },
    { wrong: "xem sét", right: "xem xét", wrongWord: "sét", rightWord: "xét" },
    { wrong: "sem xét", right: "xem xét", wrongWord: "sem", rightWord: "xem" },
    { wrong: "sây dựng", right: "xây dựng", wrongWord: "sây", rightWord: "xây" },
    { wrong: "sác nhận", right: "xác nhận", wrongWord: "sác", rightWord: "xác" },
    { wrong: "chính sác", right: "chính xác", wrongWord: "sác", rightWord: "xác" },
    { wrong: "xắp xếp", right: "sắp xếp", wrongWord: "xắp", rightWord: "sắp" },
    { wrong: "sấp xếp", right: "sắp xếp", wrongWord: "sấp", rightWord: "sắp" },
    { wrong: "thiếu xót", right: "thiếu sót", wrongWord: "xót", rightWord: "sót" },
    { wrong: "sai xót", right: "sai sót", wrongWord: "xót", rightWord: "sót" },
    { wrong: "rà xoát", right: "rà soát", wrongWord: "xoát", rightWord: "soát" },
    { wrong: "kiểm xoát", right: "kiểm soát", wrongWord: "xoát", rightWord: "soát" },
    { wrong: "xáng tạo", right: "sáng tạo", wrongWord: "xáng", rightWord: "sáng" },
    { wrong: "cơ xở", right: "cơ sở", wrongWord: "xở", rightWord: "sở" },
    { wrong: "chính xách", right: "chính sách", wrongWord: "xách", rightWord: "sách" },
    { wrong: "khảo xát", right: "khảo sát", wrongWord: "xát", rightWord: "sát" },
    { wrong: "sã hội", right: "xã hội", wrongWord: "sã", rightWord: "xã" },
    { wrong: "xức khỏe", right: "sức khỏe", wrongWord: "xức", rightWord: "sức" },
    { wrong: "thăm quan", right: "tham quan", wrongWord: "thăm", rightWord: "tham" },

    // Nhóm dấu hỏi / ngã & sai vần phổ biến
    { wrong: "chỉnh sữa", right: "chỉnh sửa", wrongWord: "sữa", rightWord: "sửa" },
    { wrong: "sữa đổi", right: "sửa đổi", wrongWord: "sữa", rightWord: "sửa" },
    { wrong: "sữa chữa", right: "sửa chữa", wrongWord: "sữa", rightWord: "sửa" },
    { wrong: "phát triễn", right: "phát triển", wrongWord: "triễn", rightWord: "triển" },
    { wrong: "triễn khai", right: "triển khai", wrongWord: "triễn", rightWord: "triển" },
    { wrong: "tiêu chuẫn", right: "tiêu chuẩn", wrongWord: "chuẫn", rightWord: "chuẩn" },
    { wrong: "hướng dẩn", right: "hướng dẫn", wrongWord: "dẩn", rightWord: "dẫn" },
    { wrong: "trích dẩn", right: "trích dẫn", wrongWord: "dẩn", rightWord: "dẫn" },
    { wrong: "sẳn sàng", right: "sẵn sàng", wrongWord: "sẳn", rightWord: "sẵn" },
    { wrong: "mâu thuẩn", right: "mâu thuẫn", wrongWord: "thuẩn", rightWord: "thuẫn" },
    { wrong: "nổ lực", right: "nỗ lực", wrongWord: "nổ", rightWord: "nỗ" },
    { wrong: "hổ trợ", right: "hỗ trợ", wrongWord: "hổ", rightWord: "hỗ" },
    { wrong: "lảnh đạo", right: "lãnh đạo", wrongWord: "lảnh", rightWord: "lãnh" },
    { wrong: "lỉnh vực", right: "lĩnh vực", wrongWord: "lỉnh", rightWord: "lĩnh" },
    { wrong: "thực tiển", right: "thực tiễn", wrongWord: "tiển", rightWord: "tiễn" },
    { wrong: "khẫn trương", right: "khẩn trương", wrongWord: "khẫn", rightWord: "khẩn" },
    { wrong: "chuyển đỗi", right: "chuyển đổi", wrongWord: "đỗi", rightWord: "đổi" },
    { wrong: "hiễu biết", right: "hiểu biết", wrongWord: "hiễu", rightWord: "hiểu" },
    { wrong: "diển biến", right: "diễn biến", wrongWord: "diển", rightWord: "diễn" },
    { wrong: "tham khão", right: "tham khảo", wrongWord: "khão", rightWord: "khảo" },
    { wrong: "cãi cách", right: "cải cách", wrongWord: "cãi", rightWord: "cải" },
    { wrong: "cãi thiện", right: "cải thiện", wrongWord: "cãi", rightWord: "cải" },
    { wrong: "tĩnh thành", right: "tỉnh thành", wrongWord: "tĩnh", rightWord: "tỉnh" },
    { wrong: "ũy ban", right: "ủy ban", wrongWord: "ũy", rightWord: "ủy" },
    { wrong: "rỏ ràng", right: "rõ ràng", wrongWord: "rỏ", rightWord: "rõ" },
    { wrong: "rỏ nét", right: "rõ nét", wrongWord: "rỏ", rightWord: "rõ" },
    { wrong: "chặt chẻ", right: "chặt chẽ", wrongWord: "chẻ", rightWord: "chẽ" },
    { wrong: "chặc chẽ", right: "chặt chẽ", wrongWord: "chặc", rightWord: "chặt" },
    { wrong: "triệt đễ", right: "triệt để", wrongWord: "đễ", rightWord: "để" },
    { wrong: "sức khõe", right: "sức khỏe", wrongWord: "khõe", rightWord: "khỏe" },

    // Nhóm tr / ch, d / gi, r / d, c / t, n / ng
    { wrong: "tập chung", right: "tập trung", wrongWord: "chung", rightWord: "trung" },
    { wrong: "trung cư", right: "chung cư", wrongWord: "trung", rightWord: "chung" },
    { wrong: "vô hình chung", right: "vô hình trung", wrongWord: "chung", rightWord: "trung" },
    { wrong: "tựu chung", right: "tựu trung", wrongWord: "chung", rightWord: "trung" },
    { wrong: "chủ chương", right: "chủ trương", wrongWord: "chương", rightWord: "trương" },
    { wrong: "chách nhiệm", right: "trách nhiệm", wrongWord: "chách", rightWord: "trách" },
    { wrong: "kiểm cha", right: "kiểm tra", wrongWord: "cha", rightWord: "tra" },
    { wrong: "giành dụm", right: "dành dụm", wrongWord: "giành", rightWord: "dành" },
    { wrong: "để giành", right: "để dành", wrongWord: "giành", rightWord: "dành" },
    { wrong: "giành riêng", right: "dành riêng", wrongWord: "giành", rightWord: "dành" },
    { wrong: "dành giật", right: "giành giật", wrongWord: "dành", rightWord: "giành" },
    { wrong: "dữ gìn", right: "giữ gìn", wrongWord: "dữ", rightWord: "giữ" },
    { wrong: "giữ dội", right: "dữ dội", wrongWord: "giữ", rightWord: "dữ" },
    { wrong: "dả sử", right: "giả sử", wrongWord: "dả", rightWord: "giả" },
    { wrong: "dải quyết", right: "giải quyết", wrongWord: "dải", rightWord: "giải" },
    { wrong: "dải pháp", right: "giải pháp", wrongWord: "dải", rightWord: "giải" },
    { wrong: "dáo dục", right: "giáo dục", wrongWord: "dáo", rightWord: "giáo" },
    { wrong: "chuẩn đoán", right: "chẩn đoán", wrongWord: "chuẩn", rightWord: "chẩn" },
    { wrong: "chỉnh chu", right: "chỉn chu", wrongWord: "chỉnh", rightWord: "chỉn" },
    { wrong: "chính muồi", right: "chín muồi", wrongWord: "chính", rightWord: "chín" },
    { wrong: "trao dồi", right: "trau dồi", wrongWord: "trao", rightWord: "trau" },
    { wrong: "trao chuốt", right: "trau chuốt", wrongWord: "trao", rightWord: "trau" },
    { wrong: "khắt phục", right: "khắc phục", wrongWord: "khắt", rightWord: "khắc" },
    { wrong: "khắc khe", right: "khắt khe", wrongWord: "khắc", rightWord: "khắt" },
    { wrong: "chắp hành", right: "chấp hành", wrongWord: "chắp", rightWord: "chấp" },
    { wrong: "nghiêm tút", right: "nghiêm túc", wrongWord: "tút", rightWord: "túc" },
    { wrong: "cặp nhật", right: "cập nhật", wrongWord: "cặp", rightWord: "cập" },
    { wrong: "khuyến khít", right: "khuyến khích", wrongWord: "khít", rightWord: "khích" },
    { wrong: "trình bài", right: "trình bày", wrongWord: "bài", rightWord: "bày" },
    { wrong: "cố gắn", right: "cố gắng", wrongWord: "gắn", rightWord: "gắng" },
    { wrong: "gắng kết", right: "gắn kết", wrongWord: "gắng", rightWord: "gắn" },
    { wrong: "nân cao", right: "nâng cao", wrongWord: "nân", rightWord: "nâng" },
    { wrong: "văn bảng", right: "văn bản", wrongWord: "bảng", rightWord: "bản" },
    { wrong: "cơ bảng", right: "cơ bản", wrongWord: "bảng", rightWord: "bản" },
    { wrong: "bản biểu", right: "bảng biểu", wrongWord: "bản", rightWord: "bảng" },
    { wrong: "bản số liệu", right: "bảng số liệu", wrongWord: "bản", rightWord: "bảng" },
    { wrong: "nghiêng cứu", right: "nghiên cứu", wrongWord: "nghiêng", rightWord: "nghiên" },
    { wrong: "liêng kết", right: "liên kết", wrongWord: "liêng", rightWord: "liên" },
    { wrong: "quyết đinh", right: "quyết định", wrongWord: "đinh", rightWord: "định" },
    { wrong: "đồn bộ", right: "đồng bộ", wrongWord: "đồn", rightWord: "đồng" },
    { wrong: "công tát", right: "công tác", wrongWord: "tát", rightWord: "tác" },
    { wrong: "hợp tát", right: "hợp tác", wrongWord: "tát", rightWord: "tác" },
    { wrong: "tát động", right: "tác động", wrongWord: "tát", rightWord: "tác" },
    { wrong: "đặt biệt", right: "đặc biệt", wrongWord: "đặt", rightWord: "đặc" },
    { wrong: "đặt trưng", right: "đặc trưng", wrongWord: "đặt", rightWord: "đặc" },
    { wrong: "đặt thù", right: "đặc thù", wrongWord: "đặt", rightWord: "đặc" },
    { wrong: "bắc buộc", right: "bắt buộc", wrongWord: "bắc", rightWord: "bắt" },
    { wrong: "nguyên tắt", right: "nguyên tắc", wrongWord: "tắt", rightWord: "tắc" },
    { wrong: "công thứt", right: "công thức", wrongWord: "thứt", rightWord: "thức" },
    { wrong: "nhận thứt", right: "nhận thức", wrongWord: "thứt", rightWord: "thức" },
    { wrong: "kiến thứt", right: "kiến thức", wrongWord: "thứt", rightWord: "thức" },
    { wrong: "tổ chứt", right: "tổ chức", wrongWord: "chứt", rightWord: "chức" },
    { wrong: "lĩnh vựt", right: "lĩnh vực", wrongWord: "vựt", rightWord: "vực" },
    { wrong: "mứt độ", right: "mức độ", wrongWord: "mứt", rightWord: "mức" },
    { wrong: "thời giang", right: "thời gian", wrongWord: "giang", rightWord: "gian" },
    { wrong: "không giang", right: "không gian", wrongWord: "giang", rightWord: "gian" },
    { wrong: "đơn giảng", right: "đơn giản", wrongWord: "giảng", rightWord: "giản" },
    { wrong: "hạng chế", right: "hạn chế", wrongWord: "hạng", rightWord: "hạn" },
    { wrong: "khách quang", right: "khách quan", wrongWord: "quang", rightWord: "quan" },
    { wrong: "chủ quang", right: "chủ quan", wrongWord: "quang", rightWord: "quan" },
    { wrong: "liên quang", right: "liên quan", wrongWord: "quang", rightWord: "quan" },
    { wrong: "cơ quang", right: "cơ quan", wrongWord: "quang", rightWord: "quan" },
    { wrong: "tổng quang", right: "tổng quan", wrongWord: "quang", rightWord: "quan" },
    { wrong: "thựt tế", right: "thực tế", wrongWord: "thựt", rightWord: "thực" },
    { wrong: "thựt trạng", right: "thực trạng", wrongWord: "thựt", rightWord: "thực" },
    { wrong: "thựt hiện", right: "thực hiện", wrongWord: "thựt", rightWord: "thực" },
    { wrong: "tình hinh", right: "tình hình", wrongWord: "hinh", rightWord: "hình" },
    { wrong: "cáng bộ", right: "cán bộ", wrongWord: "cáng", rightWord: "cán" },
    { wrong: "cung cắp", right: "cung cấp", wrongWord: "cắp", rightWord: "cấp" },
    { wrong: "phân tít", right: "phân tích", wrongWord: "tít", rightWord: "tích" },
    { wrong: "mục lụt", right: "mục lục", wrongWord: "lụt", rightWord: "lục" }
  ];

  // Các từ láy / lặp từ hoàn toàn hợp lệ trong tiếng Việt (không báo lỗi lặp từ)
  const VALID_DOUBLED_WORDS = new Set([
    "song song", "luôn luôn", "thường thường", "từng từng", "ngày ngày", "đêm đêm",
    "năm năm", "tháng tháng", "người người", "nhà nhà", "nơi nơi", "đời đời",
    "kiếp kiếp", "đều đều", "dần dần", "từ từ", "hằng hằng", "mãi mãi", "lâu lâu",
    "vừa vừa", "gần gần", "xa xa", "nhỏ nhỏ", "lớn lớn", "xanh xanh", "đỏ đỏ",
    "trắng trắng", "đen đen", "vàng vàng", "tím tím", "hồng hồng", "nhẹ nhẹ",
    "khẽ khẽ", "chầm chậm", "rưng rưng", "rào rào", "ào ào", "tươi tươi",
    "lâng lâng", "trùng trùng", "điệp điệp", "lớp lớp", "tầng tầng", "hàng hàng",
    "dòng dòng", "bước bước", "lần lần", "càng càng", "chút chút", "tí tí",
    "xíu xíu", "hơi hơi", "khá khá", "khác khác", "giống giống", "ngang ngang",
    "bằng bằng", "thẳng thẳng", "cong cong", "tròn tròn", "vuông vuông",
    "cao cao", "thấp thấp", "dài dài", "ngắn ngắn", "rộng rộng", "hẹp hẹp",
    "sâu sâu", "nóng nóng", "lạnh lạnh", "ấm ấm", "mát mát", "sáng sáng",
    "chiều chiều", "trưa trưa", "tối tối", "xưa xưa", "rồi rồi", "chăm chăm",
    "đăm đăm", "hùng hùng", "đùng đùng", "rầm rầm", "ầm ầm", "chắc chắc",
    "vui vui", "buồn buồn", "đau đau", "tưng tưng", "ngơ ngơ", "ngẩn ngẩn"
  ]);

  // Trạng thái phiên soát chính tả
  const spellState = {
    items: [], // { id, paraIdx, wrongWord, suggestion, phraseSearch, phraseOccurrenceIndex, wordOccurrenceInPhrase, context, reason }
    nextId: 1,
    activeId: null,
    highlightColor: "Yellow"
  };

  function preserveCase(source, target) {
    if (!source || !target) return target;
    if (source === source.toUpperCase() && source !== source.toLowerCase()) {
      return target.toUpperCase();
    }
    const first = source.charAt(0);
    if (first === first.toUpperCase() && first !== first.toLowerCase()) {
      return target.charAt(0).toUpperCase() + target.slice(1);
    }
    return target;
  }

  // Phân tích cấu trúc âm tiết tiếng Việt (trả về null nếu không hợp lệ)
  function parseVietnameseSyllable(rawLower) {
    const w = rawLower.normalize("NFC");
    if (!w || !/^[a-zàáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ]+$/.test(w)) {
      return null;
    }

    // Tách phụ âm đầu (onset)
    let onset = "";
    const threeChar = ["ngh"];
    const twoChar = ["ch", "gh", "gi", "kh", "ng", "nh", "ph", "qu", "th", "tr"];

    if (threeChar.some((c) => w.startsWith(c))) {
      onset = w.slice(0, 3);
    } else if (w.startsWith("gi")) {
      const afterGi = w.slice(2);
      // Nếu sau "gi" vẫn còn nguyên âm khác -> onset là "gi" (VD: giá, giờ, giữa, giường)
      // Nếu chỉ còn "i" hoặc phụ âm cuối -> onset là "g" (VD: gì, gìn, gỉ)
      if (afterGi.length > 0 && CHAR_TO_BASE_TONE[afterGi[0]]) {
        onset = "gi";
      } else {
        onset = "g";
      }
    } else if (twoChar.some((c) => w.startsWith(c))) {
      onset = w.slice(0, 2);
    } else if (w.length > 0 && !CHAR_TO_BASE_TONE[w[0]]) {
      onset = w[0];
    }

    if (!VALID_ONSETS.has(onset)) return null;
    const rimeRaw = w.slice(onset.length);
    if (!rimeRaw) return null;

    // Tách nguyên âm + thanh điệu + âm cuối trong phần vần
    let baseRime = "";
    let tone = 0;
    let toneIndexInRime = -1;
    let vowelCount = 0;
    let codaStart = -1;

    for (let i = 0; i < rimeRaw.length; i++) {
      const ch = rimeRaw[i];
      const info = CHAR_TO_BASE_TONE[ch];
      if (info) {
        if (codaStart !== -1) return null; // Nguyên âm xuất hiện sau phụ âm cuối (VD: "báocáo" không hợp lệ 1 âm tiết)
        vowelCount++;
        baseRime += info.base;
        if (info.tone !== 0) {
          if (tone !== 0) return null; // 2 dấu thanh trong cùng 1 âm tiết!
          tone = info.tone;
          toneIndexInRime = i;
        }
      } else {
        if (codaStart === -1) codaStart = i;
        baseRime += ch;
      }
    }

    if (vowelCount === 0 || !VALID_VIET_RIMES.has(baseRime)) return null;

    // Quy tắc phụ âm đầu đi với nguyên âm (k/gh/ngh vs c/g/ng)
    const firstBaseVowel = baseRime[0];
    if ((onset === "k" || onset === "gh" || onset === "ngh") && !"eiêy".includes(firstBaseVowel)) {
      return null;
    }
    if ((onset === "c" || onset === "g" || onset === "ng") && "eê".includes(firstBaseVowel)) {
      return null;
    }
    if (onset === "g" && firstBaseVowel === "i" && vowelCount > 1) {
      return null;
    }

    // Quy tắc thanh điệu với âm cuối tắc vô thanh c, ch, p, t: chỉ đi với sắc (2) hoặc nặng (5)
    const coda = codaStart === -1 ? "" : baseRime.slice(codaStart);
    if (["c", "ch", "p", "t"].includes(coda) && tone !== 2 && tone !== 5) {
      return null;
    }

    // Kiểm tra vị trí đặt dấu thanh chắc chắn sai
    let badTonePos = false;
    const vowelPart = codaStart === -1 ? baseRime : baseRime.slice(0, codaStart);
    if (tone !== 0 && vowelPart.length >= 2) {
      // Lỗi đặt dấu trên 'i', 'u', 'ư' trong nguyên âm đôi iê/yê/uô/ươ (VD: tìên, đìêu, lụân -> khoan: uô/ươ/iê)
      if ((vowelPart === "iê" || vowelPart === "yê" || vowelPart === "uô" || vowelPart === "ươ") && toneIndexInRime === 0) {
        badTonePos = true;
      }
      // Lỗi đặt dấu ở nguyên âm đầu khi có phụ âm cuối (VD: hòan, tòan, lọan, tụêt, ngụyêt)
      if (coda.length > 0 && (vowelPart === "oa" || vowelPart === "oe" || vowelPart === "uy" || vowelPart === "uê") && toneIndexInRime === 0) {
        badTonePos = true;
      }
    }

    return { onset, baseRime, vowelPart, coda, tone, toneIndexInRime, badTonePos };
  }

  // Sửa vị trí dấu thanh đặt sai (qủa -> quả, gìa -> già, hòan -> hoàn, tìên -> tiền)
  function tryFixTonePlacement(rawWord) {
    const nfc = rawWord.normalize("NFC");
    const lower = nfc.toLowerCase();

    // Trường hợp 1: q + [ùúủũụ] + nguyên âm (qủa -> quả, qúa -> quá, qúy -> quý)
    const quMatch = lower.match(/^qu([aăâeêioôơưy].*)$/);
    // Nếu chữ u có dấu:
    if (lower.startsWith("q") && lower.length >= 3 && CHAR_TO_BASE_TONE[lower[1]]?.base === "u") {
      const uInfo = CHAR_TO_BASE_TONE[lower[1]];
      if (uInfo.tone !== 0 && CHAR_TO_BASE_TONE[lower[2]]) {
        const nextV = CHAR_TO_BASE_TONE[lower[2]];
        if (nextV.tone === 0) {
          const candidate = "qu" + BASE_TO_TONED[nextV.base][uInfo.tone] + lower.slice(3);
          const parsed = parseVietnameseSyllable(candidate);
          if (parsed && !parsed.badTonePos) {
            return preserveCase(nfc, candidate);
          }
        }
      }
    }

    // Trường hợp 2: g + [ìíỉĩị] + nguyên âm (gía -> giá, gìa -> già, gìơ -> giờ)
    if (lower.startsWith("g") && lower.length >= 3 && CHAR_TO_BASE_TONE[lower[1]]?.base === "i") {
      const iInfo = CHAR_TO_BASE_TONE[lower[1]];
      if (iInfo.tone !== 0 && CHAR_TO_BASE_TONE[lower[2]]) {
        const nextV = CHAR_TO_BASE_TONE[lower[2]];
        if (nextV.tone === 0) {
          const candidate = "gi" + BASE_TO_TONED[nextV.base][iInfo.tone] + lower.slice(3);
          const parsed = parseVietnameseSyllable(candidate);
          if (parsed && !parsed.badTonePos) {
            return preserveCase(nfc, candidate);
          }
        }
      }
    }

    // Trường hợp 3: parsed hợp lệ nhưng badTonePos === true (hòan -> hoàn, tìên -> tiền, đừơng -> đường)
    const parsed = parseVietnameseSyllable(lower);
    if (parsed && parsed.badTonePos) {
      const onsetLen = parsed.onset.length;
      const rime = lower.slice(onsetLen);
      const firstInfo = CHAR_TO_BASE_TONE[rime[0]];
      const secondInfo = CHAR_TO_BASE_TONE[rime[1]];
      if (firstInfo && secondInfo && firstInfo.tone !== 0 && secondInfo.tone === 0) {
        const fixed = parsed.onset + firstInfo.base + BASE_TO_TONED[secondInfo.base][firstInfo.tone] + rime.slice(2);
        const recheck = parseVietnameseSyllable(fixed);
        if (recheck && !recheck.badTonePos) {
          return preserveCase(nfc, fixed);
        }
      }
    }

    return null;
  }

  // Tách từ dính liền không dấu cách (VD: báocáo -> báo cáo, thựchiện -> thực hiện)
  function trySplitConcatenatedWord(rawWord) {
    const nfc = rawWord.normalize("NFC");
    const lower = nfc.toLowerCase();
    if (lower.length < 4 || !VIET_DIACRITIC_RE.test(lower)) return null;

    for (let k = 2; k <= lower.length - 2; k++) {
      const left = lower.slice(0, k);
      const right = lower.slice(k);
      const pL = parseVietnameseSyllable(left);
      const pR = parseVietnameseSyllable(right);
      if (pL && !pL.badTonePos && pR && !pR.badTonePos) {
        return preserveCase(nfc, left) + " " + right;
      }
    }
    return null;
  }

  // Sửa lỗi gõ dư phím Telex hoặc lặp ký tự cuối (VD: đượcc -> được, báos -> báo)
  function tryFixTelexOrDoubleChar(rawWord) {
    const nfc = rawWord.normalize("NFC");
    const lower = nfc.toLowerCase();
    if (lower.length < 3 || !VIET_DIACRITIC_RE.test(lower)) return null;

    // 1. Dư phím dấu Telex ở cuối từ (s, f, r, x, j, w)
    if (/[sfrxjw]$/.test(lower)) {
      const stripped = lower.slice(0, -1);
      const p = parseVietnameseSyllable(stripped);
      if (p && !p.badTonePos) {
        return preserveCase(nfc, stripped);
      }
    }

    // 2. Lặp 1 ký tự liên tiếp (đượcc -> được, củaa -> của, ngườii -> người)
    for (let i = 0; i < lower.length - 1; i++) {
      if (lower[i] === lower[i + 1]) {
        const candidate = lower.slice(0, i) + lower.slice(i + 1);
        const p = parseVietnameseSyllable(candidate);
        if (p && !p.badTonePos) {
          return preserveCase(nfc, candidate);
        }
      }
    }

    // 3. Ký tự c/ch/p/t sai thanh điệu (hòc -> học, kết thùc -> kết thúc)
    if (/(?:c|ch|p|t)$/.test(lower)) {
      for (let i = lower.length - 1; i >= 0; i--) {
        const info = CHAR_TO_BASE_TONE[lower[i]];
        if (info && info.tone !== 0 && info.tone !== 2 && info.tone !== 5) {
          // Thử dấu nặng (5) trước, rồi sắc (2)
          for (const tryTone of [5, 2]) {
            const cand = lower.slice(0, i) + BASE_TO_TONED[info.base][tryTone] + lower.slice(i + 1);
            const p = parseVietnameseSyllable(cand);
            if (p && !p.badTonePos) {
              return preserveCase(nfc, cand);
            }
          }
          break;
        }
      }
    }

    return null;
  }

  function escapeRegex(str) {
    return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }

  function buildContextSnippet(text, start, end) {
    const left = Math.max(0, start - 18);
    const right = Math.min(text.length, end + 18);
    let snippet = text.slice(left, right).replace(/\s+/g, " ").trim();
    if (left > 0) snippet = "…" + snippet;
    if (right < text.length) snippet = snippet + "…";
    return snippet;
  }

  function countSubstringOccurrencesBefore(haystack, needle, limitPos) {
    let count = 0;
    let idx = 0;
    while (idx < limitPos) {
      const found = haystack.indexOf(needle, idx);
      if (found === -1 || found >= limitPos) break;
      count++;
      idx = found + needle.length;
    }
    return count;
  }

  // Quét 1 đoạn văn trả về danh sách lỗi đã sắp theo vị trí trong đoạn
  function analyzeParagraphText(text, paraIdx) {
    if (!text || !text.trim()) return [];
    const findings = [];
    const coveredSpans = [];

    const isSpanCovered = (s, e) => coveredSpans.some((sp) => !(e <= sp.start || s >= sp.end));
    const addFinding = (start, end, wrongWord, suggestion, phraseSearch, wordOccInPhrase, reason) => {
      if (isSpanCovered(start, end)) return;
      coveredSpans.push({ start, end });
      const phraseStart = text.indexOf(phraseSearch, Math.max(0, start - phraseSearch.length));
      const actualPhraseStart = phraseStart !== -1 && phraseStart <= start ? phraseStart : start;
      const phraseOccurrenceIndex = countSubstringOccurrencesBefore(text, phraseSearch, actualPhraseStart);
      findings.push({
        id: spellState.nextId++,
        paraIdx,
        start,
        wrongWord,
        suggestion,
        phraseSearch,
        phraseOccurrenceIndex,
        wordOccurrenceInPhrase: wordOccInPhrase,
        context: buildContextSnippet(text, start, end),
        reason
      });
    };

    // Bước 1: Quét các cụm từ hay viết sai (ưu tiên độ chính xác theo ngữ cảnh)
    for (const rule of CONFUSABLE_PHRASES) {
      const re = new RegExp(`(^|[^\\p{L}\\p{N}_])(${escapeRegex(rule.wrong)})(?=$|[^\\p{L}\\p{N}_])`, "giu");
      let m;
      while ((m = re.exec(text)) !== null) {
        const prefixLen = m[1].length;
        const phraseStart = m.index + prefixLen;
        const matchedPhrase = m[2];
        const phraseEnd = phraseStart + matchedPhrase.length;

        const wrongPosInPhrase = matchedPhrase.toLowerCase().indexOf(rule.wrongWord.toLowerCase());
        if (wrongPosInPhrase === -1) continue;

        const actualWrong = matchedPhrase.slice(wrongPosInPhrase, wrongPosInPhrase + rule.wrongWord.length);
        const actualRight = preserveCase(actualWrong, rule.rightWord);
        const wordStart = phraseStart + wrongPosInPhrase;
        const wordEnd = wordStart + actualWrong.length;
        const occInPhrase = countSubstringOccurrencesBefore(matchedPhrase, actualWrong, wrongPosInPhrase);

        addFinding(wordStart, wordEnd, actualWrong, actualRight, matchedPhrase, occInPhrase, "Cụm từ dễ nhầm");
      }
    }

    // Bước 2: Quét từng từ (sai vị trí dấu thanh, dính chữ không khoảng trắng, lỗi Telex/âm tiết)
    const wordRe = /\p{L}+/gu;
    let wm;
    while ((wm = wordRe.exec(text)) !== null) {
      const word = wm[0];
      const start = wm.index;
      const end = start + word.length;
      if (isSpanCovered(start, end)) continue;
      if (!VIET_DIACRITIC_RE.test(word)) continue;

      // Bỏ qua từ viết tắt toàn chữ hoa (VD: UBND, ĐHQG, TPHCM, NĐ)
      if (word.length >= 2 && word === word.toUpperCase() && !/[àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵ]/i.test(word)) {
        continue;
      }

      // 2a. Lỗi đặt sai vị trí dấu thanh (qủa -> quả, gìa -> già, hòan -> hoàn)
      const toneFix = tryFixTonePlacement(word);
      if (toneFix && toneFix !== word) {
        addFinding(start, end, word, toneFix, word, 0, "Sai vị trí dấu");
        continue;
      }

      // Kiểm tra cấu trúc âm tiết
      const parsed = parseVietnameseSyllable(word.toLowerCase());
      if (parsed && !parsed.badTonePos) continue;

      // 2b. Dính chữ không dấu cách (báocáo -> báo cáo)
      const splitFix = trySplitConcatenatedWord(word);
      if (splitFix) {
        addFinding(start, end, word, splitFix, word, 0, "Dính chữ thiếu khoảng trắng");
        continue;
      }

      // 2c. Lỗi gõ Telex / lặp ký tự / thanh điệu sai với c, ch, p, t
      const telexFix = tryFixTelexOrDoubleChar(word);
      if (telexFix && telexFix !== word) {
        addFinding(start, end, word, telexFix, word, 0, "Lỗi gõ từ");
      }
    }

    // Bước 3: Lỗi lặp 2 từ giống nhau liên tiếp (VD: "và và", "của của")
    // Chỉ xét cùng dòng (khoảng trắng ngang), cùng kiểu chữ thường và bỏ qua từ láy hợp lệ (như "song song")
    const dupRe = /(^|[^\p{L}\p{N}_])(\p{L}{2,})[ \u00A0]+(\2)(?=$|[^\p{L}\p{N}_])/gu;
    let dm;
    while ((dm = dupRe.exec(text)) !== null) {
      const pLen = dm[1].length;
      const start = dm.index + pLen;
      const fullDup = dm[0].slice(pLen);
      const firstWord = dm[2];
      const secondWord = dm[3];
      const lowerWord = firstWord.toLowerCase();
      // Chỉ bắt khi cả 2 từ viết thường giống nhau (tránh tên riêng "Long Long" hay khác hoa/thường "giá Giá")
      if (firstWord !== lowerWord || secondWord !== lowerWord) continue;
      if (VALID_DOUBLED_WORDS.has(`${lowerWord} ${lowerWord}`)) continue;
      addFinding(start, start + fullDup.length, fullDup, firstWord, fullDup, 0, "Lặp từ liên tiếp");
    }

    findings.sort((a, b) => a.start - b.start);
    return findings;
  }

  // Tìm Word.Range chính xác của 1 lỗi trong đoạn văn
  async function resolveWordRangeForItem(context, paragraphs, item) {
    const p = paragraphs[item.paraIdx];
    if (!p) return null;

    const results = p.search(item.phraseSearch, { matchCase: true, matchWholeWord: false });
    results.load("items");
    await context.sync();

    const phraseRange = results.items[item.phraseOccurrenceIndex];
    if (!phraseRange) return null;

    if (item.phraseSearch === item.wrongWord) {
      phraseRange.load("text");
      await context.sync();
      if (phraseRange.text !== item.wrongWord) return null;
      return phraseRange;
    }

    const subResults = phraseRange.search(item.wrongWord, { matchCase: true, matchWholeWord: false });
    subResults.load("items");
    await context.sync();

    const targetRange = subResults.items[item.wordOccurrenceInPhrase || 0];
    if (!targetRange) return null;
    targetRange.load("text");
    await context.sync();
    if (targetRange.text !== item.wrongWord) return null;
    return targetRange;
  }

  async function applyHighlightSafe(context, ranges, color) {
    if (!ranges || ranges.length === 0) return;
    try {
      for (const r of ranges) {
        r.font.highlightColor = color;
      }
      await context.sync();
    } catch (e) {
      // Fallback sang Yellow nếu bản Word trên máy không hỗ trợ mã hex highlight
      if (color !== "Yellow" && color !== null) {
        spellState.highlightColor = "Yellow";
        for (const r of ranges) {
          r.font.highlightColor = "Yellow";
        }
        await context.sync();
      }
    }
  }

  function updateSpellBadgesAndButtons() {
    const count = spellState.items.length;
    const badge = document.getElementById("spellCountBadge");
    if (badge) badge.textContent = String(count);

    const tabBadge = document.getElementById("spellTabBadge");
    if (tabBadge) {
      tabBadge.textContent = String(count);
      tabBadge.style.display = count > 0 ? "inline-block" : "none";
    }

    const fixAllBtn = document.getElementById("btnSpellFixAll");
    if (fixAllBtn) {
      fixAllBtn.disabled = count === 0;
      fixAllBtn.textContent = count > 0 ? `✓ Sửa tất cả (${count})` : "✓ Sửa tất cả (0)";
    }
  }

  function renderSpellList(emptyMessage = null) {
    const listEl = document.getElementById("spellListBody");
    if (!listEl) return;

    updateSpellBadgesAndButtons();

    if (spellState.items.length === 0) {
      const msg = emptyMessage || "Chưa có lỗi nào. Bấm <b>Quét lỗi</b> để kiểm tra văn bản.";
      listEl.innerHTML = `<div class="spell-empty">${msg}</div>`;
      return;
    }

    listEl.innerHTML = "";
    for (const item of spellState.items) {
      const row = document.createElement("div");
      row.className = "spell-row" + (spellState.activeId === item.id ? " active" : "");
      row.dataset.id = String(item.id);
      row.onclick = () => selectSpellItemInWord(item.id);

      const leftCol = document.createElement("div");
      leftCol.className = "spell-col-wrong";
      leftCol.title = `${item.reason}: "${item.context}" (Bấm để nhảy tới vị trí trong Word)`;
      leftCol.onclick = () => selectSpellItemInWord(item.id);

      const wrongSpan = document.createElement("div");
      wrongSpan.className = "spell-wrong-word";
      wrongSpan.textContent = item.wrongWord;

      const ctxSpan = document.createElement("div");
      ctxSpan.className = "spell-ctx";
      ctxSpan.textContent = item.context;

      leftCol.appendChild(wrongSpan);
      leftCol.appendChild(ctxSpan);

      const midCol = document.createElement("div");
      midCol.className = "spell-col-suggest";
      midCol.title = `Gợi ý sửa thành "${item.suggestion}"`;
      midCol.onclick = () => selectSpellItemInWord(item.id);
      midCol.textContent = item.suggestion;

      const actCol = document.createElement("div");
      actCol.className = "spell-col-actions";

      const btnOk = document.createElement("button");
      btnOk.type = "button";
      btnOk.className = "spell-icon-btn spell-btn-ok";
      btnOk.title = "Sửa từ này";
      btnOk.textContent = "✓";
      btnOk.onclick = (e) => {
        e.stopPropagation();
        fixSingleSpellItem(item.id);
      };

      const btnSkip = document.createElement("button");
      btnSkip.type = "button";
      btnSkip.className = "spell-icon-btn spell-btn-skip";
      btnSkip.title = "Bỏ qua & bỏ tô màu";
      btnSkip.textContent = "✕";
      btnSkip.onclick = (e) => {
        e.stopPropagation();
        ignoreSingleSpellItem(item.id);
      };

      actCol.appendChild(btnOk);
      actCol.appendChild(btnSkip);

      row.appendChild(leftCol);
      row.appendChild(midCol);
      row.appendChild(actCol);
      listEl.appendChild(row);
    }
  }

  globalTarget.scanSpellErrors = async function () {
    const highlightOn = document.getElementById("optSpellHighlight")?.checked !== false;
    try {
      showStatus("⏳ Đang quét lỗi chính tả toàn văn bản...", 0);

      await Word.run(async (context) => {
        const doc = context.document;
        const paragraphs = doc.body.paragraphs;
        paragraphs.load("items,text,style,styleBuiltIn");
        await context.sync();

        // Xóa tô màu cũ của các mục đang còn trong danh sách (nếu có) trước khi quét mới
        if (spellState.items.length > 0) {
          const oldRanges = [];
          for (const oldItem of spellState.items) {
            try {
              const r = await resolveWordRangeForItem(context, paragraphs.items, oldItem);
              if (r) oldRanges.push(r);
            } catch (e) {}
          }
          if (oldRanges.length > 0) {
            await applyHighlightSafe(context, oldRanges, null);
          }
        }

        spellState.items = [];
        spellState.nextId = 1;

        for (let i = 0; i < paragraphs.items.length; i++) {
          const p = paragraphs.items[i];
          if (typeof isTocParagraph === "function" && isTocParagraph(p)) continue;
          const found = analyzeParagraphText(p.text || "", i);
          spellState.items.push(...found);
        }

        if (highlightOn && spellState.items.length > 0) {
          const rangesToHighlight = [];
          for (const item of spellState.items) {
            try {
              const r = await resolveWordRangeForItem(context, paragraphs.items, item);
              if (r) rangesToHighlight.push(r);
            } catch (e) {}
          }
          if (rangesToHighlight.length > 0) {
            await applyHighlightSafe(context, rangesToHighlight, spellState.highlightColor);
          }
        }
      });

      if (spellState.items.length === 0) {
        renderSpellList("✅ Không phát hiện lỗi chính tả phổ biến nào!");
        showStatus("✅ Văn bản sạch, không phát hiện lỗi chính tả!");
      } else {
        renderSpellList();
        showStatus(`🔎 Phát hiện ${spellState.items.length} lỗi chính tả.`);
      }
    } catch (err) {
      showStatus("❌ Lỗi quét chính tả: " + (err?.message || err), 6000);
    }
  };

  globalTarget.selectSpellItemInWord = async function (id) {
    const item = spellState.items.find((x) => x.id === id);
    if (!item) return;

    spellState.activeId = id;
    document.querySelectorAll(".spell-row").forEach((r) => {
      r.classList.toggle("active", r.dataset.id === String(id));
    });

    try {
      await Word.run(async (context) => {
        const paragraphs = context.document.body.paragraphs;
        paragraphs.load("items");
        await context.sync();

        const range = await resolveWordRangeForItem(context, paragraphs.items, item);
        if (!range) {
          showStatus("⚠️ Không tìm thấy vị trí cũ (văn bản có thể đã sửa). Hãy bấm Quét lại.", 4000);
          return;
        }

        // Ép Word for Mac cuộn khung nhìn tới đúng vị trí từ lỗi bằng cách chọn điểm đầu rồi chọn cả từ
        try {
          const startPos = range.getRange("Start");
          startPos.select();
          await context.sync();
        } catch (e) {}

        range.select();
        await context.sync();
      });
      showStatus(`📍 Đã nhảy tới "${item.wrongWord}"`, 2000);
    } catch (err) {
      showStatus("⚠️ Không thể nhảy tới vị trí lỗi: " + (err?.message || err), 4000);
    }
  };

  globalTarget.fixSingleSpellItem = async function (id) {
    const idx = spellState.items.findIndex((x) => x.id === id);
    if (idx === -1) return;
    const item = spellState.items[idx];

    try {
      await Word.run(async (context) => {
        const paragraphs = context.document.body.paragraphs;
        paragraphs.load("items");
        await context.sync();

        const range = await resolveWordRangeForItem(context, paragraphs.items, item);
        if (!range) {
          showStatus("⚠️ Đoạn văn đã thay đổi, vui lòng bấm Quét lại.", 4000);
          return;
        }

        const inserted = range.insertText(item.suggestion, Word.InsertLocation.replace);
        inserted.font.highlightColor = null;
        await context.sync();
      });

      // Cập nhật lại occurrence index cho các lỗi còn lại cùng đoạn và cùng phraseSearch
      for (const other of spellState.items) {
        if (
          other.id !== item.id &&
          other.paraIdx === item.paraIdx &&
          other.phraseSearch === item.phraseSearch &&
          other.phraseOccurrenceIndex > item.phraseOccurrenceIndex
        ) {
          other.phraseOccurrenceIndex--;
        }
      }

      spellState.items.splice(idx, 1);
      renderSpellList(spellState.items.length === 0 ? "✅ Đã sửa xong tất cả lỗi chính tả!" : null);
      showStatus(`✅ Đã sửa "${item.wrongWord}" → "${item.suggestion}"`, 2000);
    } catch (err) {
      showStatus("❌ Lỗi khi sửa từ: " + (err?.message || err), 5000);
    }
  };

  globalTarget.ignoreSingleSpellItem = async function (id) {
    const idx = spellState.items.findIndex((x) => x.id === id);
    if (idx === -1) return;
    const item = spellState.items[idx];

    try {
      await Word.run(async (context) => {
        const paragraphs = context.document.body.paragraphs;
        paragraphs.load("items");
        await context.sync();

        const range = await resolveWordRangeForItem(context, paragraphs.items, item);
        if (range) {
          range.font.highlightColor = null;
          await context.sync();
        }
      });
    } catch (e) {}

    spellState.items.splice(idx, 1);
    renderSpellList(spellState.items.length === 0 ? "✅ Đã xử lý xong danh sách." : null);
  };

  globalTarget.fixAllSpellErrors = async function () {
    if (spellState.items.length === 0) return;
    try {
      showStatus(`⏳ Đang sửa ${spellState.items.length} lỗi chính tả...`, 0);
      let fixedCount = 0;

      await Word.run(async (context) => {
        const paragraphs = context.document.body.paragraphs;
        paragraphs.load("items");
        await context.sync();

        // Lấy sẵn tất cả Range trước khi sửa để Word giữ đúng vị trí từng con trỏ
        const resolved = [];
        for (const item of spellState.items) {
          try {
            const r = await resolveWordRangeForItem(context, paragraphs.items, item);
            if (r) resolved.push({ item, range: r });
          } catch (e) {}
        }

        // Sửa từ cuối lên đầu để an toàn vị trí trong cùng đoạn văn
        for (let i = resolved.length - 1; i >= 0; i--) {
          const { item, range } = resolved[i];
          const inserted = range.insertText(item.suggestion, Word.InsertLocation.replace);
          inserted.font.highlightColor = null;
          fixedCount++;
        }
        await context.sync();
      });

      spellState.items = [];
      renderSpellList(`✅ Đã sửa xong ${fixedCount} lỗi chính tả và tự động bỏ tô màu!`);
      showStatus(`✅ Đã sửa xong ${fixedCount} lỗi chính tả!`);
    } catch (err) {
      showStatus("❌ Lỗi khi sửa hàng loạt: " + (err?.message || err), 6000);
    }
  };

  globalTarget.clearSpellHighlights = async function () {
    if (spellState.items.length === 0) {
      showStatus("Không có đánh dấu lỗi nào đang hiển thị.", 2500);
      return;
    }
    try {
      await Word.run(async (context) => {
        const paragraphs = context.document.body.paragraphs;
        paragraphs.load("items");
        await context.sync();

        const ranges = [];
        for (const item of spellState.items) {
          try {
            const r = await resolveWordRangeForItem(context, paragraphs.items, item);
            if (r) ranges.push(r);
          } catch (e) {}
        }
        if (ranges.length > 0) {
          await applyHighlightSafe(context, ranges, null);
        }
      });
      showStatus("🧹 Đã xóa màu tô đánh dấu lỗi trên Word.", 2500);
    } catch (err) {
      showStatus("❌ Lỗi khi xóa tô màu: " + (err?.message || err), 4000);
    }
  };
  if (typeof module !== "undefined" && module.exports) {
    module.exports = { analyzeParagraphText, parseVietnameseSyllable };
  }
})();
