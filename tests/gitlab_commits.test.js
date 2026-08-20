"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const test = require("node:test");
const ExcelJS = require("exceljs");

const {
  outputPath,
  parseArgs,
  run,
  writeXlsx,
} = require("../gitlab_commits");

const sampleCommit = {
  id: "0123456789abcdef0123456789abcdef01234567",
  short_id: "01234567",
  title: "feat: 增加提交记录导出",
  author_name: "张三",
  author_email: "zhangsan@example.com",
  authored_date: "2026-08-19T09:30:00+08:00",
  committer_name: "张三",
  committer_email: "zhangsan@example.com",
  committed_date: "2026-08-19T09:35:00+08:00",
  web_url: "https://gitlab.example.com/group/project/-/commit/01234567",
  stats: { additions: 24, deletions: 6, total: 30 },
};

function sampleEnvironment(overrides = {}) {
  return {
    GIT_LAB_TOKEN: "test-token",
    GIT_LAB_URL: "https://gitlab.example.com/group/project.git",
    GIT_BRANCH: "main",
    START_DATE: "2026-08-01",
    END_DATE: "2026-08-20",
    ...overrides,
  };
}

test("parseArgs uses .env-compatible defaults", () => {
  const args = parseArgs([], sampleEnvironment());

  assert.equal(args.repository, "https://gitlab.example.com/group/project.git");
  assert.equal(args.ref, "main");
  assert.equal(args.since, "2026-08-01");
  assert.equal(args.until, "2026-08-20");
  assert.equal(args.format, "xlsx");
  assert.equal(args.withStats, true);
});

test("command-line options override environment values", () => {
  const args = parseArgs(
    ["https://gitlab.example.com/other/project", "--ref", "develop", "--since", "2026-08-10", "--no-stats"],
    sampleEnvironment(),
  );

  assert.equal(args.repository, "https://gitlab.example.com/other/project");
  assert.equal(args.ref, "develop");
  assert.equal(args.since, "2026-08-10");
  assert.equal(args.withStats, false);
});

test("outputPath uses the local export date and export_file directory", () => {
  const exportedAt = new Date(2026, 7, 20, 23, 59, 59);
  assert.equal(
    outputPath(undefined, "xlsx", exportedAt),
    path.resolve("export_file", "2026-08-20.xlsx"),
  );
});

test("writeXlsx creates a styled and typed report", async (t) => {
  const tempDirectory = fs.mkdtempSync(path.join(os.tmpdir(), "gitlab-exporter-xlsx-"));
  t.after(() => fs.rmSync(tempDirectory, { recursive: true, force: true }));
  const destination = path.join(tempDirectory, "report.xlsx");
  const exportedAt = new Date(2026, 7, 20, 10, 0, 0);

  await writeXlsx(destination, [sampleCommit], true, {
    repositoryUrl: "https://gitlab.example.com/group/project.git",
    branch: "main",
    since: new Date(2026, 7, 1, 0, 0, 0),
    until: new Date(2026, 7, 20, 23, 59, 59, 999),
    exportedAt,
  });

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(destination);
  const worksheet = workbook.getWorksheet("提交记录");

  assert.ok(worksheet);
  assert.equal(worksheet.getCell("A1").value, "GitLab 提交记录");
  assert.equal(worksheet.getCell("A1").fill.fgColor.argb, "FF16324F");
  assert.equal(worksheet.getCell("B3").value, "main");
  assert.deepEqual(worksheet.getCell("B5").value, { formula: "COUNTA(A8:A8)", result: 1 });
  assert.equal(worksheet.getCell("H5").numFmt, "#,##0");
  assert.equal(worksheet.getCell("A7").value, "短 SHA");
  assert.equal(worksheet.getCell("A8").value, sampleCommit.short_id);
  assert.equal(worksheet.getCell("A8").numFmt, "@");
  assert.equal(worksheet.getCell("J8").value.hyperlink, sampleCommit.web_url);
  assert.ok(worksheet.getCell("E8").value instanceof Date);
  assert.equal(worksheet.getCell("K8").value, 24);
  assert.equal(worksheet.getCell("L8").value, 6);
  assert.equal(worksheet.getCell("M8").value, 30);
  assert.equal(worksheet.views[0].state, "frozen");
  assert.equal(worksheet.views[0].ySplit, 7);
  assert.ok(worksheet.autoFilter);
});

test("writeXlsx preserves a SHA that resembles scientific notation", async (t) => {
  const tempDirectory = fs.mkdtempSync(path.join(os.tmpdir(), "gitlab-exporter-sha-"));
  t.after(() => fs.rmSync(tempDirectory, { recursive: true, force: true }));
  const destination = path.join(tempDirectory, "report.xlsx");
  const scientificSha = { ...sampleCommit, short_id: "3120e054" };

  await writeXlsx(destination, [scientificSha], false, {
    repositoryUrl: "https://gitlab.example.com/group/project.git",
    branch: "main",
    since: new Date(2026, 7, 1),
    until: new Date(2026, 7, 20, 23, 59, 59, 999),
    exportedAt: new Date(2026, 7, 20, 10, 0, 0),
  });

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(destination);
  assert.deepEqual(workbook.getWorksheet("提交记录").getCell("A8").value, {
    richText: [{ text: "3120e054" }],
  });
});

test("run exports from environment configuration without CLI arguments", async (t) => {
  const tempDirectory = fs.mkdtempSync(path.join(os.tmpdir(), "gitlab-exporter-run-"));
  t.after(() => fs.rmSync(tempDirectory, { recursive: true, force: true }));
  const exportedAt = new Date(2026, 7, 20, 11, 0, 0);
  let receivedToken;
  let receivedOptions;

  const exitCode = await run([], {
    environment: sampleEnvironment({ EXPORT_DIRECTORY: tempDirectory }),
    now: exportedAt,
    createClient(token) {
      receivedToken = token;
      return {
        async listCommits(_projectId, _since, _until, options) {
          receivedOptions = options;
          return [sampleCommit];
        },
      };
    },
  });

  assert.equal(exitCode, 0);
  assert.equal(receivedToken, "test-token");
  assert.equal(receivedOptions.ref, "main");
  assert.equal(receivedOptions.withStats, true);
  assert.equal(fs.existsSync(path.join(tempDirectory, "2026-08-20.xlsx")), true);
});
