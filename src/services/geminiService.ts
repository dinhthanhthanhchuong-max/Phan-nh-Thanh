import { GoogleGenerativeAI } from "@google/generative-ai";

// We use the environment variable provided by the platform
const apiKey = process.env.GEMINI_API_KEY || "";
const genAI = new GoogleGenerativeAI(apiKey);

export async function generateExamFromMatrix(
  matrixText: string,
  subject: string,
  grade: string,
  duration: string
) {
  const modelName = "gemini-3-flash-preview";
  const model = genAI.getGenerativeModel({ model: modelName });

  const prompt = `
Bạn là chuyên gia hàng đầu về giáo dục tiểu học Việt Nam, chương trình GDPT 2018, và thiết kế ma trận đề thi.
Nhiệm vụ của bạn là phân tích ma trận dưới đây và sinh một đề thi hoàn chỉnh.

THÔNG TIN ĐỀ:
- Môn: ${subject}
- Lớp: ${grade}
- Thời gian: ${duration}

MA TRẬN ĐỀ THI:
${matrixText}

YÊU CẦU BẮT BUỘC:
1. BÁM SÁT MA TRẬN: Mỗi câu hỏi phải đúng chủ đề, đúng mức độ nhận thức (Nhận biết, Thông hiểu, Vận dụng, Vận dụng cao) và đúng số lượng câu.
2. PHÙ HỢP TIỂU HỌC: Ngôn ngữ đơn giản, rõ ràng, không đánh đố, gần gũi thực tế.
3. CHUẨN GDPT 2018: Phát triển năng lực, phẩm chất.
4. CẤU TRÚC ĐỀ: Phần I (Trắc nghiệm), Phần II (Tự luận).
5. ĐÁP ÁN & HƯỚNG DẪN CHẤM: Chi tiết từng ý, thang điểm rõ ràng.
6. CHẤT LƯỢNG: Không sai kiến thức, trắc nghiệm có 4 phương án (1 đúng, 3 nhiễu hợp lý).

ĐỊNH DẠNG OUTPUT (Markdown):
## 1. THÔNG TIN ĐỀ
## 2. MA TRẬN HIỂU ĐƯỢC (Tóm tắt lại cấu trúc ma trận bạn đã phân tích)
## 3. ĐỀ THI
### PHẦN I: TRẮC NGHIỆM
### PHẦN II: TỰ LUẬN
## 4. ĐÁP ÁN
## 5. HƯỚNG DẪN CHẤM
## 6. MÃ ĐỀ KHÁC (Gợi ý cách đảo đề hoặc một mã đề B tóm tắt)
`;

  try {
    const result = await model.generateContent(prompt);
    const response = await result.response;
    return response.text();
  } catch (error) {
    console.error("Gemini API Error:", error);
    throw new Error("Không thể tạo đề thi. Vui lòng kiểm tra lại ma trận hoặc thử lại sau.");
  }
}
