(function (root, factory) {
  "use strict";
  if (typeof module === "object" && module.exports) {
    var OfficeAgentTools = require("./officeAgentTools");
    var OfficeAgentLoop = require("./officeAgentLoop");
    module.exports = factory(OfficeAgentTools, OfficeAgentLoop);
  } else {
    root.OfficeTools = root.OfficeTools || {};
    var agentTools = root.OfficeTools.OfficeAgentTools;
    var agentLoop = root.OfficeTools.OfficeAgentLoop;
    root.OfficeTools.OfficeAgent = factory(agentTools, agentLoop);
  }
}(typeof self !== "undefined" ? self : this, function (OfficeAgentTools, OfficeAgentLoop) {
  "use strict";

  return {
    OfficeAgentTools: OfficeAgentTools,
    OfficeAgentLoop: OfficeAgentLoop,
    executeAgentTool: OfficeAgentTools.executeAgentTool,
    runAgentLoop: OfficeAgentLoop.runAgentLoop,
    getGeminiToolsDeclaration: OfficeAgentTools.getGeminiToolsDeclaration,
    getOpenAIToolsDeclaration: OfficeAgentTools.getOpenAIToolsDeclaration
  };
}));
