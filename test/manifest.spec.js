import fs from "fs";
import path from "path";
import { describe, expect, it } from "vitest";

describe("appsscript manifest", () => {
  it("declares a web app so urlfetch_stats is reachable over HTTP", () => {
    const manifest = JSON.parse(
      fs.readFileSync(path.join(process.cwd(), "appsscript.json"), "utf8")
    );
    expect(manifest.webapp).toEqual({
      executeAs: "USER_DEPLOYING",
      access: "ANYONE_ANONYMOUS",
    });
  });
});
