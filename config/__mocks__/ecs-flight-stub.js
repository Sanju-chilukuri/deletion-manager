// Stub for @msinternal/ecs-flight: an internal-only package that resolves inside the real
// SharePoint page (SPLoader) but is never published to npm, so it can't be imported under plain
// Jest. Any @microsoft/sp-* package that imports it transitively breaks unit tests without this.
// Flighting isn't meaningful in a test run, so no-ops are correct here.
exports.initializeEcsClientFeatures = function initializeEcsClientFeatures() {};
exports.isEcsFlightEnabled = function isEcsFlightEnabled() {
  return false;
};
