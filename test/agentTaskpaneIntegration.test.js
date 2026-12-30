const test = require("node:test");
const assert = require("node:assert/strict");

const OfficeAgent = require("../src/agent");
const OfficeAgentTools = OfficeAgent.OfficeAgentTools;
const OfficeAgentLoop = OfficeAgent.OfficeAgentLoop;

test("Agent Taskpane Integration - mô phỏng toàn trình ReAct từ giao diện người dùng", async () => {
  const stepsTracked = [];

  // Giả lập backend AI (Gemini / 9router qua /api/chat)
  let turnCounter = 0;
  const mockChatServer = async (messages, tools) => {
    turnCounter++;
    if (turnCounter === 1) {
      return {
        text: "Tôi sẽ quét bảng tính để kiểm tra cấu trúc cột.",
        toolCalls: [
          {
            id: "call_step1",
            name: "scan_workspace",
            args: { host: "excel" }
          }
        ]
      };
    }
    if (turnCounter === 2) {
      return {
        text: "Tôi phát hiện cột Tổng tiền cần công thức tính = Số lượng * Đơn giá. Đang tiến hành ghi công thức...",
        toolCalls: [
          {
            id: "call_step2",
            name: "apply_formula_plan",
            args: {
              sheetName: "DoanhThu",
              targetAddress: "E2:E50",
              formula: "=RC[-2]*RC[-1]"
            }
          }
        ]
      };
    }
    if (turnCounter === 3) {
      return {
        text: "Đang định dạng lại phông chữ và viền bảng...",
        toolCalls: [
          {
            id: "call_step3",
            name: "apply_styling",
            args: {
              host: "excel",
              fontName: "Times New Roman",
              fontSize: 11
            }
          }
        ]
      };
    }
    return {
      text: "Đã hoàn tất phân tích, tính toán công thức Doanh thu và chuẩn hóa định dạng bảng tính.",
      toolCalls: []
    };
  };

  // Chạy vòng lặp tích hợp với chế độ mock Excel runner
  const result = await OfficeAgentLoop.runAgentLoop({
    userGoal: "Tự động phân tích sheet DoanhThu, tính cột thành tiền và format bảng đẹp chuẩn",
    host: "excel",
    aiCaller: mockChatServer,
    contextOptions: {
      run: (cb) => cb({
        workbook: {
          worksheets: {
            items: [{ name: "DoanhThu", position: 0, visibility: "Visible" }],
            load: () => {},
            getActiveWorksheet: () => ({
              getUsedRange: () => ({
                load: () => {},
                address: "A1:E50",
                rowCount: 50,
                columnCount: 5,
                values: [["Mã", "Tên", "Số lượng", "Đơn giá", "Thành tiền"]],
                formulas: [["", "", "", "", ""]],
                format: { font: {} },
                getRow: () => ({ format: { font: {}, fill: {} } })
              })
            }),
            getItem: () => ({
              getRange: () => ({
                load: () => {},
                values: [[1000]],
                text: [["1000"]]
              })
            })
          }
        },
        sync: () => Promise.resolve()
      })
    },
    onStep: (ev) => {
      stepsTracked.push(ev);
    }
  });

  assert.equal(result.success, true);
  assert.equal(result.completed, true);
  assert.equal(result.turns, 4);
  assert.equal(result.actionsTaken.length, 3);

  // Xác minh trình tự các bước đúng chuẩn Agentic
  const toolNames = result.actionsTaken.map(a => a.name);
  assert.deepEqual(toolNames, ["scan_workspace", "apply_formula_plan", "apply_styling"]);

  // Xác minh các sự kiện phát ra cho giao diện người dùng
  const eventTypes = stepsTracked.map(e => e.type);
  assert.ok(eventTypes.includes("step_start"));
  assert.ok(eventTypes.includes("agent_thought"));
  assert.ok(eventTypes.includes("tool_call"));
  assert.ok(eventTypes.includes("tool_result"));
  assert.ok(eventTypes.includes("finish"));

  assert.ok(result.finalMessage.includes("Đã hoàn tất"));
});
