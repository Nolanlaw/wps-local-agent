// SPDX-License-Identifier: Apache-2.0
/* Entry loaded by the WPS-generated host page. */
(function (root) {
  "use strict";

  // Ribbon callbacks may be resolved before the relative script finishes loading.
  root.WpsCoreProbe = function () {
    if (!root.WpsCoreBridge) {
      root.alert("JSAPI 诊断模块尚未加载。");
      return;
    }
    root.alert(JSON.stringify(root.WpsCoreBridge.probe(), null, 2));
  };
  const script = document.createElement("script");
  script.src = "js/bridge.js";
  document.head.appendChild(script);
})(globalThis);
