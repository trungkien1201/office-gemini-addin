"use strict";

const EventEmitter = require("events");
const { getTeacherDatabase } = require("./db");

class JobQueue extends EventEmitter {
  constructor(options = {}) {
    super();
    this.maxCpuJobs = options.maxCpuJobs || 1;
    this.maxAiJobs = options.maxAiJobs || 2;
    this.activeCpuCount = 0;
    this.activeAiCount = 0;
    this.cancelledJobs = new Set();
    this.sseClients = new Map(); // jobId -> Set(res)
    this.customDb = (options && options.db)
      ? options.db
      : (options && typeof options.updateJob === "function" ? options : null);
  }

  getDb() {
    return this.customDb || getTeacherDatabase();
  }

  isCancelled(jobId) {
    return this.cancelledJobs.has(jobId);
  }

  cancelJob(jobId) {
    this.cancelledJobs.add(jobId);
    const db = this.getDb();
    db.updateJob(jobId, {
      status: "cancelled",
      message: "Tác vụ đã bị người dùng hủy."
    });
    this.emitProgress(jobId, { status: "cancelled", progress: 0, message: "Tác vụ đã bị người dùng hủy." });
    this.emit("job:cancel", jobId);
  }

  registerSseClient(jobId, res) {
    if (!this.sseClients.has(jobId)) {
      this.sseClients.set(jobId, new Set());
    }
    const set = this.sseClients.get(jobId);
    set.add(res);

    res.on("close", () => {
      set.delete(res);
      if (set.size === 0) {
        this.sseClients.delete(jobId);
      }
    });
  }

  emitProgress(jobId, data) {
    this.emit(`job:${jobId}`, data);
    const clients = this.sseClients.get(jobId);
    if (clients) {
      const payload = `data: ${JSON.stringify({ jobId, ...data })}\n\n`;
      for (const res of clients) {
        try {
          res.write(payload);
        } catch (_) {}
      }
    }
  }

  async runJob(jobId, type, taskFn) {
    const isAi = type.includes("ai") || type.includes("plan") || type.includes("slide_ai");
    const db = this.getDb();

    // Check cancellation
    if (this.isCancelled(jobId)) {
      db.updateJob(jobId, { status: "cancelled", message: "Đã hủy trước khi bắt đầu." });
      return;
    }

    if (isAi) {
      while (this.activeAiCount >= this.maxAiJobs) {
        await new Promise(r => setTimeout(r, 200));
        if (this.isCancelled(jobId)) return;
      }
      this.activeAiCount++;
    } else {
      while (this.activeCpuCount >= this.maxCpuJobs) {
        await new Promise(r => setTimeout(r, 200));
        if (this.isCancelled(jobId)) return;
      }
      this.activeCpuCount++;
    }

    try {
      db.updateJob(jobId, { status: "running", progress: 5, message: "Đang bắt đầu xử lý..." });
      this.emitProgress(jobId, { status: "running", progress: 5, message: "Đang bắt đầu xử lý..." });

      const progressCallback = (percent, message) => {
        if (this.isCancelled(jobId)) throw new Error("Tác vụ đã bị hủy.");
        db.updateJob(jobId, { progress: percent, message });
        this.emitProgress(jobId, { status: "running", progress: percent, message });
      };

      const result = await taskFn(progressCallback);

      if (this.isCancelled(jobId)) {
        db.updateJob(jobId, { status: "cancelled", message: "Tác vụ đã bị hủy." });
        this.emitProgress(jobId, { status: "cancelled", message: "Tác vụ đã bị hủy." });
        return;
      }

      db.updateJob(jobId, { status: "completed", progress: 100, message: "Hoàn tất thành công.", result });
      this.emitProgress(jobId, { status: "completed", progress: 100, message: "Hoàn tất thành công.", result });
    } catch (err) {
      const isUserCancel = this.isCancelled(jobId) || (err && err.message && err.message.includes("hủy"));
      const status = isUserCancel ? "cancelled" : "failed";
      const message = isUserCancel ? "Tác vụ đã bị người dùng hủy." : (err.message || "Lỗi không xác định khi thực thi tác vụ.");
      db.updateJob(jobId, { status, error: message, message });
      this.emitProgress(jobId, { status, error: message, message });
    } finally {
      if (isAi) {
        this.activeAiCount = Math.max(0, this.activeAiCount - 1);
      } else {
        this.activeCpuCount = Math.max(0, this.activeCpuCount - 1);
      }
      this.cancelledJobs.delete(jobId);
    }
  }

  /**
   * Helper to await completion, failure, or cancellation of a queued job.
   * @param {string} jobId
   * @param {number} timeoutMs
   * @returns {Promise<object>} Finished job record from database
   */
  async waitForJob(jobId, timeoutMs = 15000) {
    const db = this.getDb();
    const startTime = Date.now();
    while (Date.now() - startTime < timeoutMs) {
      const job = db.getJob(jobId);
      if (job && (job.status === "completed" || job.status === "failed" || job.status === "cancelled")) {
        return job;
      }
      await new Promise(r => setTimeout(r, 50));
    }
    throw new Error(`Timed out waiting for job ${jobId} after ${timeoutMs}ms`);
  }
}

let defaultQueue = null;
function getJobQueue() {
  if (!defaultQueue) {
    defaultQueue = new JobQueue();
  }
  return defaultQueue;
}

module.exports = { JobQueue, getJobQueue };
