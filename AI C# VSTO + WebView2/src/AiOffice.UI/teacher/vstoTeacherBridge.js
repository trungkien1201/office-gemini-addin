(function (root) {
  "use strict";

  var vstoCall = null;
  var onVstoEvent = null;

  try {
    if (root.parent && root.parent !== root && typeof root.parent.__vstoCall === "function") {
      vstoCall = root.parent.__vstoCall;
      onVstoEvent = root.parent.__vstoOnEvent;
    }
  } catch (_) {}

  if (typeof vstoCall !== "function" && typeof root.__vstoCall === "function") {
    vstoCall = root.__vstoCall;
    onVstoEvent = root.__vstoOnEvent;
  }

  // Top-level standalone Teacher window (opened via open_teacher_window) sets up own chrome.webview RPC
  if (typeof vstoCall !== "function") {
    var pendingCalls = Object.create(null);
    var eventListeners = Object.create(null);
    var callSeq = 0;

    if (root.chrome && root.chrome.webview && typeof root.chrome.webview.addEventListener === "function") {
      root.chrome.webview.addEventListener("message", function (event) {
        var msg = event && event.data;
        if (typeof msg === "string") {
          try { msg = JSON.parse(msg); } catch (_) { return; }
        }
        if (!msg || typeof msg !== "object") return;

        if (msg.type === "event" && msg.event) {
          var list = eventListeners[msg.event];
          if (Array.isArray(list)) {
            for (var i = 0; i < list.length; i++) {
              try { list[i](msg.data); } catch (_) {}
            }
          }
          return;
        }

        if (msg.id && pendingCalls[msg.id]) {
          var deferred = pendingCalls[msg.id];
          delete pendingCalls[msg.id];
          if (msg.ok) deferred.resolve(msg.data);
          else {
            var err = new Error(msg.error || "VSTO bridge error");
            err.status = msg.statusCode || 500;
            err.code = msg.code || (msg.data && msg.data.code) || null;
            deferred.reject(err);
          }
        }
      });
    }

    vstoCall = function (action, payload) {
      return new Promise(function (resolve, reject) {
        if (!root.chrome || !root.chrome.webview || typeof root.chrome.webview.postMessage !== "function") {
          reject(new Error("WebView2 host bridge chưa sẵn sàng."));
          return;
        }
        callSeq += 1;
        var id = "tbridge_" + Date.now() + "_" + callSeq;
        pendingCalls[id] = { resolve: resolve, reject: reject };
        root.chrome.webview.postMessage({ id: id, action: action, payload: payload || {} });
      });
    };

    onVstoEvent = function (eventName, listener) {
      if (!eventListeners[eventName]) eventListeners[eventName] = [];
      eventListeners[eventName].push(listener);
      return function () {
        var arr = eventListeners[eventName];
        if (!arr) return;
        var idx = arr.indexOf(listener);
        if (idx >= 0) arr.splice(idx, 1);
      };
    };

    root.__vstoCall = vstoCall;
    root.__vstoOnEvent = onVstoEvent;

    // Also handle standalone postMessage calls if opened outside taskpane iframe
    root.addEventListener("message", function (ev) {
      if (!ev || !ev.data || ev.source !== root) return;
      if (ev.data.type === "check-word-host") {
        vstoCall("get_host_info", {}).then(function (info) {
          root.postMessage({
            type: "word-host-status",
            requestId: ev.data.requestId || null,
            isWord: Boolean(info && info.hasWord)
          }, "*");
        }).catch(function () {});
      } else if (ev.data.type === "insert-docx-to-word") {
        var reqId = ev.data.requestId || null;
        vstoCall("word_insert_docx_section", {
          base64Docx: ev.data.base64 || null,
          insertLocation: ev.data.insertLocation || "End",
          addPageBreak: Boolean(ev.data.addPageBreak),
          dividerType: ev.data.dividerType || (ev.data.addPageBreak ? "pageBreak" : "none"),
          dayHeader: ev.data.dayHeader || null,
          insertSignatureOnly: Boolean(ev.data.insertSignatureOnly)
        }).then(function (res) {
          var ok = !res || res.success !== false;
          var resMsg = (res && res.error) || undefined;
          var resCode = (res && res.code) || (!ok && typeof resMsg === "string" && resMsg.indexOf("Chưa có tài liệu Word") !== -1 ? "NOT_IN_WORD" : undefined);
          root.postMessage({ type: "insert-docx-result", requestId: reqId, success: ok, error: resMsg, code: resCode }, "*");
        }).catch(function (err) {
          var errMsg = err && err.message ? err.message : String(err);
          var errCode = (err && err.code) || (typeof errMsg === "string" && errMsg.indexOf("Chưa có tài liệu Word") !== -1 ? "NOT_IN_WORD" : undefined);
          root.postMessage({ type: "insert-docx-result", requestId: reqId, success: false, error: errMsg, code: errCode }, "*");
        });
      }
    });
  }

  root.__vstoTeacherCall = vstoCall;

  // Lightweight offline Office shim so teacher.js works without external appsforoffice CDN
  if (typeof root.Office === "undefined") {
    var parentHost = null;
    try {
      if (root.parent && root.parent !== root && root.parent.Office && root.parent.Office.context && root.parent.Office.context.host) {
        parentHost = root.parent.Office.context.host;
      }
    } catch (_) {}
    if (!parentHost) {
      try {
        var hostParam = new URLSearchParams(root.location && root.location.search ? root.location.search : "").get("host");
        if (hostParam) parentHost = hostParam;
      } catch (_) {}
    }

    function resolveHostFromInfo(info) {
      if (info && info.hasWord) return info.host || "Word";
      if (info && info.hasExcel) return "Excel";
      if (info && info.hasWord === false && info.hasExcel === false) return null;
      return (info && info.host) || null;
    }

    var officeShim = {
      HostType: { Word: "Word", Excel: "Excel", PowerPoint: "PowerPoint" },
      initialize: function () {},
      onReady: function (cb) {
        var finish = function (resolvedHost) {
          var info = { host: resolvedHost || null, platform: "PC" };
          if (typeof cb === "function") {
            setTimeout(function () { cb(info); }, 0);
          }
          return info;
        };
        if (parentHost) {
          return Promise.resolve().then(function () { return finish(parentHost); });
        }
        if (typeof vstoCall === "function") {
          return vstoCall("get_host_info", {}).then(function (hostInfo) {
            var resolved = resolveHostFromInfo(hostInfo);
            if (resolved) {
              parentHost = resolved;
              officeShim.context.host = resolved;
            }
            return finish(resolved);
          }).catch(function () {
            return finish(null);
          });
        }
        return Promise.resolve().then(function () { return finish(null); });
      },
      context: { host: parentHost }
    };

    if (!parentHost && typeof vstoCall === "function") {
      vstoCall("get_host_info", {}).then(function (hostInfo) {
        var resolved = resolveHostFromInfo(hostInfo);
        if (resolved) {
          parentHost = resolved;
          officeShim.context.host = resolved;
        }
      }).catch(function () {});
    }

    root.Office = officeShim;
  }

  function base64ToUint8Array(b64) {
    var clean = String(b64 || "").replace(/^data:[^;]+;base64,/i, "");
    var binary = root.atob(clean);
    var len = binary.length;
    var bytes = new Uint8Array(len);
    for (var i = 0; i < len; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
    return bytes;
  }

  function buildHeadersMap(contentType, filename) {
    var headers = {};
    headers["content-type"] = contentType || "application/json; charset=utf-8";
    if (filename) {
      headers["content-disposition"] = 'attachment; filename="' + String(filename).replace(/"/g, "") + '"';
    }
    return {
      get: function (name) {
        return headers[String(name || "").toLowerCase()] || null;
      }
    };
  }

  function buildFetchResponse(res) {
    var status = (res && res.statusCode) || 200;
    var ok = status >= 200 && status < 300;
    var contentType = (res && res.contentType) || "application/json; charset=utf-8";
    var filename = (res && res.filename) || "";
    var headers = buildHeadersMap(contentType, filename);

    if (res && res.isBase64 && typeof res.bodyBase64 === "string") {
      var bytes = base64ToUint8Array(res.bodyBase64);
      var blob = new Blob([bytes], { type: contentType || "application/octet-stream" });
      return {
        ok: ok,
        status: status,
        statusText: ok ? "OK" : "Error",
        headers: headers,
        blob: function () { return Promise.resolve(blob); },
        arrayBuffer: function () { return Promise.resolve(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)); },
        text: function () { return Promise.resolve(""); },
        json: function () { return Promise.reject(new Error("Binary response")); }
      };
    }

    var data = res && Object.prototype.hasOwnProperty.call(res, "data") ? res.data : (res || {});
    var rawText = typeof data === "string" ? data : JSON.stringify(data);
    return {
      ok: ok,
      status: status,
      statusText: ok ? "OK" : "Error",
      headers: headers,
      json: function () {
        if (typeof data === "string") {
          try { return Promise.resolve(JSON.parse(data)); } catch (e) { return Promise.reject(e); }
        }
        return Promise.resolve(data);
      },
      text: function () { return Promise.resolve(rawText); },
      blob: function () { return Promise.resolve(new Blob([rawText], { type: contentType })); },
      arrayBuffer: function () { return Promise.resolve(new TextEncoder().encode(rawText).buffer); }
    };
  }

  function parseUrlPath(inputUrl) {
    var raw = typeof inputUrl === "string" ? inputUrl : (inputUrl && inputUrl.url ? inputUrl.url : "");
    if (!raw) return "";
    if (raw.indexOf("https://app.local") === 0) {
      raw = raw.substring("https://app.local".length);
    }
    return raw;
  }

  var nativeFetch = typeof root.fetch === "function" ? root.fetch.bind(root) : null;
  root.fetch = function (input, init) {
    var url = parseUrlPath(input);
    var cleanPath = url.split("?")[0];

    if (cleanPath === "/api/shared-config") {
      var cfgMethod = String((init && init.method) || "GET").toUpperCase();
      var cfgBody = {};
      if (init && init.body && typeof init.body === "string") {
        try { cfgBody = JSON.parse(init.body); } catch (_) {}
      }
      var action = cfgMethod === "POST" ? "save_shared_config" : "get_shared_config";
      return vstoCall(action, cfgBody).then(function (data) {
        return buildFetchResponse({ statusCode: 200, data: data });
      }).catch(function (err) {
        var errMsg = err && err.message ? err.message : String(err);
        var errCode = (err && err.code) || (typeof errMsg === "string" && errMsg.indexOf("Chưa có tài liệu Word") !== -1 ? "NOT_IN_WORD" : undefined);
        return buildFetchResponse({ statusCode: (err && err.status) || 500, data: { error: errMsg, code: errCode } });
      });
    }

    if (cleanPath.indexOf("/api/teacher/") === 0) {
      var method = String((init && init.method) || "GET").toUpperCase();
      var rawBody = null;
      if (init && typeof init.body === "string") {
        rawBody = init.body;
      } else if (init && init.body && typeof init.body === "object") {
        try { rawBody = JSON.stringify(init.body); } catch (_) {}
      }
      return vstoCall("teacher_http_request", {
        method: method,
        url: url,
        body: rawBody
      }).then(function (res) {
        return buildFetchResponse(res);
      }).catch(function (err) {
        var errMsg = err && err.message ? err.message : String(err);
        var errCode = (err && err.code) || (typeof errMsg === "string" && errMsg.indexOf("Chưa có tài liệu Word") !== -1 ? "NOT_IN_WORD" : undefined);
        return buildFetchResponse({
          statusCode: (err && err.status) || 500,
          data: { error: errMsg, code: errCode }
        });
      });
    }

    if (nativeFetch) return nativeFetch(input, init);
    return Promise.reject(new Error("Fetch unavailable for: " + url));
  };

  // Virtual EventSource replacing Express SSE for week-runs and jobs
  var NativeEventSource = root.EventSource;
  root.EventSource = function VstoEventSource(url) {
    var cleanUrl = parseUrlPath(url).split("?")[0];
    var runMatch = cleanUrl.match(/^\/api\/teacher\/v2\/week-runs\/([^/]+)\/events$/);
    var jobMatch = cleanUrl.match(/^\/api\/teacher\/jobs\/([^/]+)\/events$/);

    if (!runMatch && !jobMatch && NativeEventSource) {
      return new NativeEventSource(url);
    }

    var targetRunId = runMatch ? decodeURIComponent(runMatch[1]) : null;
    var targetJobId = jobMatch ? decodeURIComponent(jobMatch[1]) : null;
    var closed = false;
    var listeners = Object.create(null);

    var es = {
      url: url,
      readyState: 0,
      onopen: null,
      onmessage: null,
      onerror: null,
      addEventListener: function (type, fn) {
        if (!listeners[type]) listeners[type] = [];
        listeners[type].push(fn);
      },
      removeEventListener: function (type, fn) {
        var arr = listeners[type];
        if (!arr) return;
        var idx = arr.indexOf(fn);
        if (idx >= 0) arr.splice(idx, 1);
      },
      close: function () {
        if (closed) return;
        closed = true;
        es.readyState = 2;
        if (unsub) {
          try { unsub(); } catch (_) {}
        }
      }
    };

    function emitEvent(eventType, dataObj) {
      if (closed) return;
      var payloadStr = typeof dataObj === "string" ? dataObj : JSON.stringify(dataObj || {});
      var ev = { type: eventType || "message", data: payloadStr };
      if (eventType === "message" || !eventType) {
        if (typeof es.onmessage === "function") {
          try { es.onmessage(ev); } catch (_) {}
        }
      }
      var list = listeners[eventType || "message"];
      if (Array.isArray(list)) {
        for (var i = 0; i < list.length; i++) {
          try { list[i](ev); } catch (_) {}
        }
      }
    }

    var unsub = null;
    if (typeof onVstoEvent === "function") {
      if (targetRunId) {
        unsub = onVstoEvent("teacher_week_run_event", function (payload) {
          if (closed || !payload) return;
          if (payload.runId && payload.runId !== targetRunId) return;
          emitEvent("message", payload);
          if (payload.type && payload.type !== "message") {
            emitEvent(payload.type, payload);
          }
        });
      } else if (targetJobId) {
        unsub = onVstoEvent("teacher_job_event", function (payload) {
          if (closed || !payload) return;
          if (payload.jobId && payload.jobId !== targetJobId) return;
          emitEvent("message", payload);
        });
      }
    }

    setTimeout(function () {
      if (closed) return;
      es.readyState = 1;
      if (typeof es.onopen === "function") {
        try { es.onopen({ type: "open" }); } catch (_) {}
      }
      if (targetRunId) {
        vstoCall("teacher_http_request", { method: "GET", url: "/api/teacher/v2/week-runs/" + encodeURIComponent(targetRunId) })
          .then(function (res) {
            if (closed || !res || !res.data || !res.data.run) return;
            emitEvent("message", {
              type: "snapshot",
              runId: targetRunId,
              status: res.data.run.status,
              stage: res.data.run.stage,
              progress: res.data.progress || null,
              run: res.data.run,
              items: res.data.items || null,
              preflight: res.data.preflight || null,
              exportDownloadUrl: res.data.exportDownloadUrl || null
            });
          }).catch(function () {});
      }
    }, 0);

    return es;
  };

  function triggerVstoDownload(downloadUrl, suggestedFilename) {
    var cleanUrl = parseUrlPath(downloadUrl);
    return root.fetch(cleanUrl, { method: "GET" }).then(function (resp) {
      if (!resp.ok) throw new Error("Không tải được tệp (" + resp.status + ").");
      var cd = resp.headers && resp.headers.get ? resp.headers.get("content-disposition") : "";
      var fileName = suggestedFilename || "";
      if (!fileName && cd) {
        var m = cd.match(/filename="?([^"]+)"?/i);
        if (m) fileName = m[1];
      }
      if (!fileName) {
        fileName = cleanUrl.indexOf("zip") >= 0 || cleanUrl.indexOf("export") >= 0 ? "giao_an_tuan.zip" : "giao_an.docx";
      }
      return resp.blob().then(function (blob) {
        var objUrl = URL.createObjectURL(blob);
        var link = root.document.createElement("a");
        link.href = objUrl;
        link.download = fileName;
        link.style.display = "none";
        root.document.body.appendChild(link);
        link.click();
        setTimeout(function () {
          try { URL.revokeObjectURL(objUrl); } catch (_) {}
          try { root.document.body.removeChild(link); } catch (_) {}
        }, 1500);
      });
    });
  }

  root.__vstoTriggerDownload = triggerVstoDownload;

  if (root.document && typeof root.document.addEventListener === "function") {
    root.document.addEventListener("click", function (ev) {
      var target = ev.target;
      while (target && target !== root.document) {
        if (target.tagName === "A") {
          var rawHref = target.getAttribute("href") || "";
          if (rawHref.indexOf("/api/teacher/") === 0 && rawHref.indexOf("/download") >= 0) {
            ev.preventDefault();
            triggerVstoDownload(rawHref, target.getAttribute("download") || "").catch(function (err) {
              if (root.console && root.console.error) root.console.error("[VSTO Download]", err);
            });
            return;
          }
          break;
        }
        target = target.parentNode;
      }
    }, true);
  }
}(typeof window !== "undefined" ? window : globalThis));
