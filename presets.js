const PRESETS = {
  tap_chi_ld: {
    name: "Tạp chí L&D / Nghiên cứu tự do & Quốc tế",
    desc: "Times New Roman • 12pt • Lề đều 2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 12, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 2.5, mBottom: 2.5, mLeft: 2.5, mRight: 2.5,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: false
  },
  tieu_chuan_dh: {
    name: "Tiêu chuẩn ĐH — Đồ án / Khóa luận chung",
    desc: "Times New Roman • 13pt • Lề T3.5 - P2 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 13, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.5, mRight: 2.0,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  ufm: {
    name: "UFM - Trường ĐH Tài chính - Marketing",
    desc: "Times New Roman • 13pt • Lề T3.5 - P2 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 13, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.5, mRight: 2.0,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  ufm_sdh: {
    name: "UFM (Sau đại học) - Luận văn / Đề án Thạc sĩ",
    desc: "Times New Roman • 13pt • Lề T3.5 - P2 - Tr3.5 - D3.0 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 13, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 3.5, mBottom: 3.0, mLeft: 3.5, mRight: 2.0,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  ueh: {
    name: "UEH - Đại học Kinh tế TP.HCM",
    desc: "Times New Roman • 13pt • Lề T3.5 - P2 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 13, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.5, mRight: 2.0,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  ftu: {
    name: "FTU - Trường Đại học Ngoại thương",
    desc: "Times New Roman • 14pt • Lề T3.5 - P2 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 14, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.5, mRight: 2.0,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  neu: {
    name: "NEU - Đại học Kinh tế Quốc dân",
    desc: "Times New Roman • 14pt • Lề T3.5 - P2 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 14, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.5, mRight: 2.0,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  hust: {
    name: "HUST - Đại học Bách khoa Hà Nội",
    desc: "Times New Roman • 13pt • Lề T3.0 - P2 - Tr2.0 - D2.0 cm • Giãn dòng 1.3",
    fontFamily: "Times New Roman", fontSize: 13, lineSpacing: 1.3,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.0,
    mTop: 2.0, mBottom: 2.0, mLeft: 3.0, mRight: 2.0,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  hcmus: {
    name: "HCMUS - ĐH Khoa học Tự nhiên",
    desc: "Times New Roman • 13pt • Lề T3.5 - P2 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 13, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.5, mRight: 2.0,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  uit: {
    name: "UIT - ĐH Công nghệ Thông tin",
    desc: "Times New Roman • 13pt • Lề T3.5 - P2 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 13, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.5, mRight: 2.0,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  fpt: {
    name: "FPTU - Trường Đại học FPT",
    desc: "Times New Roman • 13pt • Lề T3.0 - P2 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 13, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.0, mRight: 2.0,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  tonducthang: {
    name: "TDTU - Trường ĐH Tôn Đức Thắng",
    desc: "Times New Roman • 13pt • Lề T3.5 - P2 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 13, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.5, mRight: 2.0,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  bku: {
    name: "HCMUT (Bách Khoa ĐHQG-HCM)",
    desc: "Times New Roman • 13pt • Lề T3.5 - P2 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 13, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.5, mRight: 2.0,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  ulis: {
    name: "ĐH Ngoại ngữ - ĐHQGHN (HANU / ULIS)",
    desc: "Times New Roman • 13pt • Lề T3.5 - P2 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 13, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.5, mRight: 2.0,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  intl_thesis: {
    name: "International Thesis / Dissertation",
    desc: "Times New Roman • 12pt • Lề T3.5 - P2.54 - Tr2.54 - D2.54 cm • Giãn dòng 2.0",
    fontFamily: "Times New Roman", fontSize: 12, lineSpacing: 2.0,
    spaceBefore: 0, spaceAfter: 0, firstIndent: 1.27,
    mTop: 2.54, mBottom: 2.54, mLeft: 3.5, mRight: 2.54,
    alignment: "Left", pageNumPos: "bottom_center", hideFirstPage: true
  },
  chinese_gbt: {
    name: "Tiếng Trung (GB/T 7714)",
    desc: "Times New Roman • 12pt • Lề T3.0 - P2.5 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 12, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 0.74,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.0, mRight: 2.5,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  japanese: {
    name: "Tiếng Nhật (卒業論文)",
    desc: "Times New Roman • 11pt • Lề T3.0 - P2.5 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 11, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 0.5,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.0, mRight: 2.5,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  korean: {
    name: "Tiếng Hàn (졸업논문)",
    desc: "Times New Roman • 11pt • Lề T3.0 - P2.5 - Tr2.5 - D2.5 cm • Giãn dòng 1.5",
    fontFamily: "Times New Roman", fontSize: 11, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 0.5,
    mTop: 2.5, mBottom: 2.5, mLeft: 3.0, mRight: 2.5,
    alignment: "Justified", pageNumPos: "bottom_center", hideFirstPage: true
  },
  ieee: {
    name: "IEEE Transactions (Kỹ thuật & CNTT)",
    desc: "Times New Roman • 10pt • Lề T1.9 - P1.9 - Tr1.9 - D2.54 cm • Giãn dòng 1.0",
    fontFamily: "Times New Roman", fontSize: 10, lineSpacing: 1.0,
    spaceBefore: 0, spaceAfter: 4, firstIndent: 0.5,
    mTop: 1.9, mBottom: 2.54, mLeft: 1.9, mRight: 1.9,
    alignment: "Justified", pageNumPos: "top_right", hideFirstPage: false
  },
  harvard: {
    name: "Harvard UK Style",
    desc: "Times New Roman • 12pt • Lề đều 2.54 cm • Giãn dòng 1.5 • Căn trái",
    fontFamily: "Times New Roman", fontSize: 12, lineSpacing: 1.5,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 0,
    mTop: 2.54, mBottom: 2.54, mLeft: 2.54, mRight: 2.54,
    alignment: "Left", pageNumPos: "bottom_center", hideFirstPage: true
  },
  apa7: {
    name: "Chuẩn Quốc tế APA 7th Edition",
    desc: "Times New Roman • 12pt • Lề đều 2.54 cm (1 inch) • Giãn dòng 2.0 • Căn trái",
    fontFamily: "Times New Roman", fontSize: 12, lineSpacing: 2.0,
    spaceBefore: 0, spaceAfter: 0, firstIndent: 1.27,
    mTop: 2.54, mBottom: 2.54, mLeft: 2.54, mRight: 2.54,
    alignment: "Left", pageNumPos: "top_right", hideFirstPage: false
  },
  nd30: {
    name: "Hành chính Nhà nước (Nghị định 30/2020)",
    desc: "Times New Roman • 14pt • Lề T3.0 - P1.5 - Tr2.0 - D2.0 cm • Giãn dòng 1.15",
    fontFamily: "Times New Roman", fontSize: 14, lineSpacing: 1.15,
    spaceBefore: 0, spaceAfter: 6, firstIndent: 1.27,
    mTop: 2.0, mBottom: 2.0, mLeft: 3.0, mRight: 1.5,
    alignment: "Justified", pageNumPos: "top_center", hideFirstPage: true
  }
};

if (typeof window !== "undefined") {
  window.PRESETS = PRESETS;
}
