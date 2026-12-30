(function (root) {
  "use strict";

  var pendingCalls = Object.create(null);
  var eventListeners = Object.create(null);
  var callSeq = 0;

  function parseQueryParam(name) {
    try {
      var params = new URLSearchParams(root.location.search || "");
      return params.get(name);
    } catch (_) {
      return null;
    }
  }

  var detectedHost = parseQueryParam("host") || "Word";
  if (/excel/i.test(detectedHost)) detectedHost = "Excel";
  else if (/word/i.test(detectedHost)) detectedHost = "Word";

  function onWebViewMessage(event) {
    var msg = event && event.data;
    if (typeof msg === "string") {
      try { msg = JSON.parse(msg); } catch (_) { return; }
    }
    if (!msg || typeof msg !== "object") return;

    if (msg.type === "event" && msg.event) {
      var handlers = eventListeners[msg.event];
      if (Array.isArray(handlers)) {
        for (var i = 0; i < handlers.length; i++) {
          try { handlers[i](msg.data, msg); } catch (_) {}
        }
      }
      return;
    }

    if (msg.id && pendingCalls[msg.id]) {
      var deferred = pendingCalls[msg.id];
      delete pendingCalls[msg.id];
      clearTimeout(deferred.timer);
      if (msg.ok) {
        deferred.resolve(msg.data);
      } else {
        var err = new Error(msg.error || "VSTO bridge error");
        err.status = msg.statusCode || 500;
        err.code = msg.code || (msg.data && msg.data.code) || null;
        deferred.reject(err);
      }
    }
  }

  if (root.chrome && root.chrome.webview && typeof root.chrome.webview.addEventListener === "function") {
    root.chrome.webview.addEventListener("message", onWebViewMessage);
  }

  function vstoCall(action, payload, runId) {
    return new Promise(function (resolve, reject) {
      if (!root.chrome || !root.chrome.webview || typeof root.chrome.webview.postMessage !== "function") {
        reject(new Error("WebView2 host bridge chưa sẵn sàng."));
        return;
      }
      callSeq += 1;
      var id = runId || ("vsto_" + Date.now() + "_" + callSeq);
      function expire() {
        delete pendingCalls[id];
        if (action === "run_agent_loop" || action === "excel_quality_scan" || action === "smart_template_export" || action === "word_review_scan")
          vstoCall("cancel_agent_run", { runId: id }).catch(function () {});
        reject(new Error("Hết thời gian chờ phản hồi từ Office."));
      }
      var timer = setTimeout(expire, action === "smart_template_export" ? 1800000 : action === "run_agent_loop" ? 600000 : 300000);
      pendingCalls[id] = { resolve: resolve, reject: reject, timer: timer };
      try {
        root.chrome.webview.postMessage({ id: id, action: action, payload: payload || {} });
      } catch (error) {
        clearTimeout(timer);
        delete pendingCalls[id];
        reject(error);
      }
    });
  }

  function subscribeVstoEvent(eventName, listener) {
    if (!eventListeners[eventName]) eventListeners[eventName] = [];
    eventListeners[eventName].push(listener);
    return function unsubscribe() {
      var list = eventListeners[eventName];
      if (!list) return;
      var idx = list.indexOf(listener);
      if (idx >= 0) list.splice(idx, 1);
    };
  }

  root.__vstoCall = vstoCall;
  root.__vstoOnEvent = subscribeVstoEvent;

  // Map /api/* routes directly to C# WebViewBridgeDispatcher
  function mapApiRequest(method, url, bodyObj) {
    var cleanUrl = String(url || "").split("?")[0];
    var upperMethod = String(method || "GET").toUpperCase();
    if (cleanUrl === "/api/shared-config") {
      return upperMethod === "POST"
        ? vstoCall("save_shared_config", bodyObj || {})
        : vstoCall("get_shared_config", {});
    }
    if (cleanUrl === "/api/models") return vstoCall("fetch_models", bodyObj || {});
    if (cleanUrl === "/api/chat") return vstoCall("ai_chat", bodyObj || {});
    if (cleanUrl === "/api/web-lookup") return vstoCall("web_lookup", bodyObj || {});
    if (cleanUrl === "/api/render-docx") return vstoCall("render_docx", bodyObj || {});
    if (cleanUrl === "/api/open-browser") return vstoCall("open_external_url", bodyObj || {});
    return null;
  }

  // Intercept XMLHttpRequest for /api/*
  var NativeXHR = root.XMLHttpRequest;
  if (NativeXHR) {
    root.XMLHttpRequest = function VstoXMLHttpRequest() {
      var nativeXhr = null;
      var reqMethod = "GET";
      var reqUrl = "";
      var reqHeaders = {};
      var isApi = false;
      var listeners = {};
      var self = {
        readyState: 0,
        status: 0,
        statusText: "",
        responseText: "",
        response: "",
        timeout: 0,
        onreadystatechange: null,
        onload: null,
        onerror: null,
        open: function (method, url, asyncFlag) {
          reqMethod = method;
          reqUrl = url;
          isApi = String(url || "").indexOf("/api/") === 0;
          if (!isApi) {
            nativeXhr = new NativeXHR();
            nativeXhr.open(method, url, asyncFlag !== false);
          } else {
            self.readyState = 1;
          }
        },
        setRequestHeader: function (k, v) {
          reqHeaders[k] = v;
          if (nativeXhr) nativeXhr.setRequestHeader(k, v);
        },
        addEventListener: function (type, fn) {
          if (nativeXhr) nativeXhr.addEventListener(type, fn);
          else {
            listeners[type] = listeners[type] || [];
            listeners[type].push(fn);
          }
        },
        send: function (body) {
          if (nativeXhr) {
            nativeXhr.onreadystatechange = self.onreadystatechange;
            nativeXhr.onload = self.onload;
            nativeXhr.onerror = self.onerror;
            nativeXhr.timeout = self.timeout;
            nativeXhr.send(body);
            return;
          }
          var parsedBody = {};
          if (body && typeof body === "string") {
            try { parsedBody = JSON.parse(body); } catch (_) { parsedBody = {}; }
          } else if (body && typeof body === "object") {
            parsedBody = body;
          }
          var promise = mapApiRequest(reqMethod, reqUrl, parsedBody);
          if (!promise) {
            self.readyState = 4;
            self.status = 404;
            self.responseText = JSON.stringify({ error: "Route not mapped: " + reqUrl });
            if (typeof self.onreadystatechange === "function") self.onreadystatechange();
            return;
          }
          promise.then(function (data) {
            self.readyState = 4;
            self.status = 200;
            self.statusText = "OK";
            self.responseText = JSON.stringify(data || {});
            self.response = self.responseText;
            if (typeof self.onreadystatechange === "function") self.onreadystatechange();
            if (typeof self.onload === "function") self.onload();
          }).catch(function (err) {
            self.readyState = 4;
            self.status = err && err.status ? err.status : 500;
            self.statusText = "Error";
            self.responseText = JSON.stringify({ error: err && err.message ? err.message : String(err) });
            self.response = self.responseText;
            if (typeof self.onreadystatechange === "function") self.onreadystatechange();
            if (typeof self.onerror === "function") self.onerror(err);
          });
        }
      };
      return self;
    };
  }

  // Intercept window.fetch for /api/*
  var nativeFetch = typeof root.fetch === "function" ? root.fetch.bind(root) : null;
  root.fetch = function (input, init) {
    var url = typeof input === "string" ? input : (input && input.url ? input.url : "");
    if (String(url).indexOf("/api/") === 0) {
      var method = (init && init.method) || "GET";
      var bodyObj = {};
      if (init && init.body && typeof init.body === "string") {
        try { bodyObj = JSON.parse(init.body); } catch (_) {}
      }
      var mapped = mapApiRequest(method, url, bodyObj);
      if (mapped) {
        return mapped.then(function (data) {
          var bodyStr = JSON.stringify(data || {});
          return {
            ok: true,
            status: 200,
            json: function () { return Promise.resolve(data || {}); },
            text: function () { return Promise.resolve(bodyStr); }
          };
        }).catch(function (err) {
          var errPayload = { error: err && err.message ? err.message : String(err) };
          return {
            ok: false,
            status: err && err.status ? err.status : 500,
            json: function () { return Promise.resolve(errPayload); },
            text: function () { return Promise.resolve(JSON.stringify(errPayload)); }
          };
        });
      }
    }
    if (nativeFetch) return nativeFetch(input, init);
    return Promise.reject(new Error("Fetch unavailable for: " + url));
  };

  // Per-document settings cache backed by VSTO document custom properties + per-document localStorage fallback
  var currentDocIdentity = null;
  var settingsCacheByDoc = Object.create(null);
  var activeSyncPromise = null;
  var activeSyncKey = null;
  var initialSyncPromise = null;
  var syncSeq = 0;

  function normalizeHostName(host) {
    var raw = host || detectedHost;
    if (/excel/i.test(raw)) return "Excel";
    if (/word/i.test(raw)) return "Word";
    if (/powerpoint/i.test(raw)) return "PowerPoint";
    return raw;
  }

  function applyDocIdentity(identity) {
    if (!identity || typeof identity !== "object") return currentDocIdentity;
    var host = normalizeHostName(identity.host);
    detectedHost = host;

    var docKey = identity.documentKey ? String(identity.documentKey) : "";
    var fullName = identity.fullName ? String(identity.fullName) : "";
    var name = identity.name ? String(identity.name) : "";
    var isSaved = Boolean(identity.isSaved);

    currentDocIdentity = {
      host: host,
      documentKey: docKey,
      name: name,
      fullName: fullName,
      isSaved: isSaved
    };

    if (root.Office && root.Office.context) {
      root.Office.context.host = host;
      if (root.Office.context.document) {
        root.Office.context.document.url = fullName || docKey || "";
        root.Office.context.document.documentKey = docKey || "";
      }
    }
    return currentDocIdentity;
  }

  function getActiveDocumentKey() {
    if (currentDocIdentity && currentDocIdentity.documentKey) {
      return String(currentDocIdentity.documentKey);
    }
    if (currentDocIdentity && currentDocIdentity.fullName) {
      return String(currentDocIdentity.fullName);
    }
    if (root.Office && root.Office.context && root.Office.context.document) {
      if (root.Office.context.document.documentKey) {
        return String(root.Office.context.document.documentKey);
      }
      if (root.Office.context.document.url) {
        return String(root.Office.context.document.url);
      }
    }
    return "";
  }

  function getDocLocalStorageKey(docKey, key) {
    if (!docKey) return "";
    return "vsto_doc_" + encodeURIComponent(String(docKey)) + "_" + String(key);
  }

  function withTimeout(promise, ms, fallbackValue) {
    return new Promise(function (resolve) {
      var settled = false;
      var timer = setTimeout(function () {
        if (!settled) {
          settled = true;
          resolve(fallbackValue);
        }
      }, ms);
      Promise.resolve(promise).then(function (val) {
        if (!settled) {
          settled = true;
          clearTimeout(timer);
          resolve(val);
        }
      }).catch(function () {
        if (!settled) {
          settled = true;
          clearTimeout(timer);
          resolve(fallbackValue);
        }
      });
    });
  }

  function syncDocumentContext(overrideIdentity) {
    var hasOverride = Boolean(overrideIdentity && typeof overrideIdentity === "object");
    var overrideKey = hasOverride
      ? String(overrideIdentity.documentKey || overrideIdentity.fullName || "")
      : "";

    if (activeSyncPromise && ((!hasOverride && !overrideKey) || (overrideKey && overrideKey === activeSyncKey))) {
      return activeSyncPromise;
    }

    var mySeq = ++syncSeq;
    var identityPromise;
    if (hasOverride) {
      applyDocIdentity(overrideIdentity);
      identityPromise = Promise.resolve(currentDocIdentity);
    } else {
      identityPromise = withTimeout(
        vstoCall("get_document_identity", {}).then(function (identity) {
          if (mySeq !== syncSeq) return currentDocIdentity;
          if (identity && typeof identity === "object") {
            return applyDocIdentity(identity);
          }
          return currentDocIdentity;
        }).catch(function () {
          return currentDocIdentity;
        }),
        1500,
        currentDocIdentity
      );
    }

    activeSyncKey = overrideKey || "__auto__";
    var runPromise = identityPromise.then(function (identity) {
      if (mySeq !== syncSeq) return currentDocIdentity;
      var lookupKey = (identity && (identity.documentKey || identity.fullName)) || getActiveDocumentKey();
      var payload = lookupKey
        ? { key: "gemini_chat_history", documentKey: lookupKey }
        : { key: "gemini_chat_history" };
      return withTimeout(
        vstoCall("doc_settings_remove", payload).then(function (res) {
          if (mySeq !== syncSeq) return currentDocIdentity;
          if (res && res.documentKey) {
            if (!currentDocIdentity) {
              applyDocIdentity({ host: detectedHost, documentKey: String(res.documentKey) });
            } else if (!currentDocIdentity.documentKey) {
              currentDocIdentity.documentKey = String(res.documentKey);
              if (root.Office && root.Office.context && root.Office.context.document) {
                root.Office.context.document.documentKey = String(res.documentKey);
                if (!root.Office.context.document.url) {
                  root.Office.context.document.url = String(res.documentKey);
                }
              }
            }
          }
          return currentDocIdentity;
        }).catch(function () {
          return currentDocIdentity;
        }),
        1500,
        currentDocIdentity
      );
    });

    activeSyncPromise = runPromise;
    runPromise.then(function () {
      if (activeSyncPromise === runPromise) {
        activeSyncPromise = null;
        activeSyncKey = null;
      }
    }, function () {
      if (activeSyncPromise === runPromise) {
        activeSyncPromise = null;
        activeSyncKey = null;
      }
    });
    return runPromise;
  }

  root.__vstoSyncDocumentContext = syncDocumentContext;

  // Complete Office.js polyfill backed by VSTO COM bridge
  root.Office = {
    HostType: { Word: "Word", Excel: "Excel", PowerPoint: "PowerPoint" },
    AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
    CoercionType: { Text: "text", Html: "html", Matrix: "matrix" },
    FileType: { Text: "text", Compressed: "compressed" },
    initialize: function () {},
    onReady: function (cb) {
      var readyPromise = initialSyncPromise || Promise.resolve(currentDocIdentity);
      return readyPromise.then(function () {
        var info = {
          host: detectedHost,
          platform: "PC",
          documentKey: (currentDocIdentity && currentDocIdentity.documentKey) || "",
          name: (currentDocIdentity && currentDocIdentity.name) || "",
          fullName: (currentDocIdentity && currentDocIdentity.fullName) || "",
          isSaved: Boolean(currentDocIdentity && currentDocIdentity.isSaved)
        };
        if (typeof cb === "function") {
          try { cb(info); } catch (_) {}
        }
        return info;
      });
    },
    context: {
      host: detectedHost,
      ui: {
        openBrowserWindow: function (url) {
          return vstoCall("open_external_url", { url: url });
        }
      },
      requirements: {
        isSetSupported: function () { return true; }
      },
      document: {
        url: "",
        documentKey: "",
        settings: {
          get: function (key) {
            if (String(key).toLowerCase() === "gemini_chat_history") return null;
            var activeKey = getActiveDocumentKey();
            if (!activeKey) return null;
            var docCache = settingsCacheByDoc[activeKey];
            if (docCache && Object.prototype.hasOwnProperty.call(docCache, key)) {
              return docCache[key];
            }
            try {
              var lsKey = getDocLocalStorageKey(activeKey, key);
              return lsKey ? root.localStorage.getItem(lsKey) : null;
            } catch (_) {
              return null;
            }
          },
          set: function (key, val) {
            if (String(key).toLowerCase() === "gemini_chat_history") return;
            var activeKey = getActiveDocumentKey();
            if (activeKey) {
              if (!settingsCacheByDoc[activeKey]) {
                settingsCacheByDoc[activeKey] = Object.create(null);
              }
              settingsCacheByDoc[activeKey][key] = val;
              try {
                var lsKey = getDocLocalStorageKey(activeKey, key);
                if (lsKey) root.localStorage.setItem(lsKey, val);
              } catch (_) {}
            }
            vstoCall("doc_settings_set", {
              key: key,
              value: typeof val === "string" ? val : JSON.stringify(val),
              documentKey: activeKey
            }).catch(function () {});
          },
          remove: function (key) {
            var activeKey = getActiveDocumentKey();
            if (activeKey) {
              if (settingsCacheByDoc[activeKey]) {
                delete settingsCacheByDoc[activeKey][key];
              }
              try {
                var lsKey = getDocLocalStorageKey(activeKey, key);
                if (lsKey) root.localStorage.removeItem(lsKey);
              } catch (_) {}
            }
            vstoCall("doc_settings_remove", {
              key: key,
              documentKey: activeKey
            }).catch(function () {});
          },
          saveAsync: function (cb) {
            if (typeof cb === "function") cb({ status: "succeeded" });
          }
        },
        getSelectedDataAsync: function (coercionType, options, callback) {
          var cb = typeof options === "function" ? options : callback;
          vstoCall("get_selection_text", {}).then(function (res) {
            if (typeof cb === "function") cb({ status: "succeeded", value: (res && res.text) || "" });
          }).catch(function (err) {
            if (typeof cb === "function") cb({ status: "failed", error: err });
          });
        },
        setSelectedDataAsync: function (data, options, callback) {
          var cb = typeof options === "function" ? options : callback;
          var asHtml = Boolean(options && options.coercionType === "html");
          vstoCall("set_selection_content", { text: String(data || ""), asHtml: asHtml }).then(function (res) {
            if (typeof cb === "function") cb({ status: res && res.success !== false ? "succeeded" : "failed" });
          }).catch(function (err) {
            if (typeof cb === "function") cb({ status: "failed", error: err });
          });
        },
        getFileAsync: function (fileType, options, callback) {
          var cb = typeof options === "function" ? options : callback;
          vstoCall("get_full_document_text", {}).then(function (res) {
            var text = (res && res.text) || "";
            if (typeof cb === "function") {
              cb({
                status: "succeeded",
                value: {
                  sliceCount: 1,
                  getSliceAsync: function (_idx, sliceCb) {
                    sliceCb({ status: "succeeded", value: { data: text } });
                  },
                  closeAsync: function (closeCb) {
                    if (typeof closeCb === "function") closeCb({ status: "succeeded" });
                  }
                }
              });
            }
          }).catch(function (err) {
            if (typeof cb === "function") cb({ status: "failed", error: err });
          });
        }
      }
    }
  };

  subscribeVstoEvent("document_changed", function (info) {
    if (info && typeof info === "object") {
      applyDocIdentity(info);
    }
    syncDocumentContext(info && typeof info === "object" ? info : undefined);
  });

  initialSyncPromise = withTimeout(syncDocumentContext(), 3500, currentDocIdentity);
}(typeof window !== "undefined" ? window : globalThis));
