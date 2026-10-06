"use strict";

/**
 * Integrated STEM Strategy (Tích hợp STEM trong môn học)
 * Engineering design process integrated into subject learning (total 35 minutes).
 */
const stemIntegrationStrategy = {
  type: "integrated_stem",
  name: "Chiến lược dạy học Tiết học Tích hợp STEM",
  defaultDuration: 35,
  phases: [
    {
      phaseId: "dat_van_de",
      name: "Khởi động và Xác định vấn đề thực tiễn",
      suggestedDuration: 5,
      description: "Giáo viên nêu tình huống thực tế đời sống; học sinh nhận diện thử thách STEM và tiêu chí sản phẩm cần đạt."
    },
    {
      phaseId: "kien_thuc_nen_y_tuong",
      name: "Nghiên cứu kiến thức nền và Đề xuất giải pháp",
      suggestedDuration: 15,
      description: "Vận dụng kiến thức môn học (Toán, Tự nhiên và Xã hội, Công nghệ); thảo luận nhóm phác thảo ý tưởng thiết kế sản phẩm."
    },
    {
      phaseId: "lap_ban_ve_ke_hoach",
      name: "Lập bản thiết kế và Lựa chọn vật liệu",
      suggestedDuration: 10,
      description: "Vẽ phác thảo mô hình/sản phẩm; lập danh sách vật liệu tái chế, đồ dùng cần chuẩn bị; phân công nhiệm vụ trong nhóm."
    },
    {
      phaseId: "chia_se_phuong_an",
      name: "Chia sẻ phương án và Chuẩn bị thực hiện",
      suggestedDuration: 5,
      description: "Đại diện nhóm trình bày ý tưởng thiết kế; các nhóm góp ý; giáo viên kết luận và dặn dò cho tiết chế tạo tiếp theo."
    }
  ],
  buildPromptGuidelines({ item, sourceBundle, blueprint }) {
    return [
      "- Tuân thủ quy trình STEM: Xác định vấn đề -> Nghiên cứu kiến thức nền -> Lập bản thiết kế -> Chia sẻ phương án.",
      "- Phải nêu rõ tiêu chí của sản phẩm STEM (kích thước, tính năng, vật liệu thân thiện).",
      "- Phải tách biệt rõ phần tiết môn học chính với phần tích hợp STEM (ví dụ TNXH T2 kết hợp STEM T1: T1 tập trung vào thiết kế ý tưởng, chuẩn bị vật liệu)."
    ].join("\n");
  }
};

module.exports = { stemIntegrationStrategy };
