// SPDX-License-Identifier: Apache-2.0
(function (root) {
  "use strict";

  function property(application, key) {
    try {
      const value = application[key];
      return typeof value === "string" ? value.slice(0, 96) : null;
    } catch {
      return null;
    }
  }

  function probe() {
    const application = root.Application ?? root.wps;
    return Object.freeze({
      schema: "wps-core-jsapi-probe/v1",
      available: Boolean(application),
      application: application ? property(application, "Name") : null,
      build: application ? property(application, "Version") : null
    });
  }

  root.WpsCoreBridge = Object.freeze({ probe });
})(globalThis);
