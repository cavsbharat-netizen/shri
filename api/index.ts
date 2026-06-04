import { createRequire } from "module";
const require = createRequire(import.meta.url);

let app;
try {
  // @ts-ignore
  const pkg = require("../dist/server.cjs");
  app = pkg.app;
} catch (err) {
  // During local development or initial build linting, fall back to TS raw import
  // @ts-ignore
  const { app: tsApp } = require("../server");
  app = tsApp;
}

export default app;


