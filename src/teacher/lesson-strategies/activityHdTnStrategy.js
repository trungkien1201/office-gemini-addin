"use strict";

/**
 * Experiential Activities Strategy (Hoạt động trải nghiệm - HĐTN)
 * 3 standard modules: flag_ceremony, thematic_activity, class_meeting (total 35 minutes).
 */
const activityHdTnStrategy = {
  type: "thematic_activity",
  name: "Chiến lược dạy học Hoạt động trải nghiệm",
  defaultDuration: 35,
  resolvePhases(subType = "thematic_activity") {
    if (subType === "flag_ceremony") {
      return [
        { phaseId: "nghi_le", name: "Nghi lễ chào cờ", suggestedDuration: 10, description: "Hát Quốc ca, Đội ca, nghe nhận xét thi đua toàn trường." },
        { phaseId: "sinh_hoat_chu_de", name: "Sinh hoạt chủ đề dưới cờ", suggestedDuration: 20, description: "Xem tiểu phẩm/văn nghệ hoặc nghe báo cáo chuyên đề theo kế hoạch nhà trường." },
        { phaseId: "tong_ket_nhiem_vu", name: "Tổng kết và Nhận nhiệm vụ tuần mới", suggestedDuration: 5, description: "Ghi nhớ các trọng tâm hành động trong tuần." }
      ];
    }
    if (subType === "class_meeting") {
      return [
        { phaseId: "khoi_dong", name: "Khởi động", suggestedDuration: 3, description: "Hát tập thể hoặc trò chơi vui vẻ đầu tiết sinh hoạt." },
        { phaseId: "so_ket_tuan", name: "Sơ kết hoạt động trong tuần", suggestedDuration: 15, description: "Ban cán sự lớp báo cáo tình hình học tập, nề nếp; học sinh đóng góp ý kiến; GVCN nhận xét biểu dương." },
        { phaseId: "ke_hoach_tuan_toi", name: "Xây dựng kế hoạch tuần tới", suggestedDuration: 12, description: "Thảo luận mục tiêu tuần mới; phân công nhiệm vụ cho các tổ/cá nhân." },
        { phaseId: "sinh_hoat_chuyen_de", name: "Sinh hoạt văn nghệ / Trò chơi gắn kết", suggestedDuration: 5, description: "Hoạt động tập thể tạo tinh thần đoàn kết trong lớp." }
      ];
    }
    // Default thematic_activity
    return [
      { phaseId: "khoi_dong", name: "Khởi động", suggestedDuration: 4, description: "Hoạt động trải nghiệm cảm xúc hoặc trò chơi kết nối chủ đề." },
      { phaseId: "kham_pha", name: "Khám phá chủ đề trải nghiệm", suggestedDuration: 12, description: "Chia sẻ cảm xúc, hành vi qua tranh ảnh, tình huống." },
      { phaseId: "thuc_hanh_trai_nghiem", name: "Thực hành trải nghiệm", suggestedDuration: 14, description: "Thực hiện hành động cụ thể, làm sản phẩm hoặc xử lý tình huống nhóm." },
      { phaseId: "chia_se_cam_nghi", name: "Chia sẻ cảm nghĩ và Vận dụng", suggestedDuration: 5, description: "Bày tỏ cảm nhận, cam kết thực hiện việc tốt trong gia đình và trường lớp." }
    ];
  },
  buildPromptGuidelines({ item, sourceBundle, blueprint }) {
    return [
      "- Tuân thủ đặc trưng của Hoạt động trải nghiệm: Trực tiếp tham gia -> Khám phá cảm xúc -> Thực hành hành vi -> Chia sẻ cam kết.",
      "- Tránh biến thành tiết dạy lý thuyết; chú trọng vào cảm xúc, thái độ, kỹ năng sống và hành vi thực tiễn của học sinh."
    ].join("\n");
  }
};

module.exports = { activityHdTnStrategy };
