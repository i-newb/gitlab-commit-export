#!/usr/bin/env node
"use strict";

const fs = require("node:fs");
const http = require("node:http");
const https = require("node:https");
const path = require("node:path");
const dotenv = require("dotenv");
const ExcelJS = require("exceljs");

const USER_AGENT = "gitlab-commit-exporter-node/1.0";
const DEFAULT_TIMEOUT = 30_000;
const DEFAULT_RETRIES = 3;
const DEFAULT_EXPORT_DIRECTORY = "export_file";
const WORKSHEET_NAME = "提交记录";
const HEADER_ROW = 7;
const COLUMNS = [
  ["short_id", "短 SHA"],
  ["title", "提交标题"],
  ["author_name", "作者"],
  ["author_email", "作者邮箱"],
  ["authored_date", "作者时间"],
  ["committer_name", "提交者"],
  ["committer_email", "提交者邮箱"],
  ["committed_date", "提交时间"],
  ["id", "完整 SHA"],
  ["web_url", "提交链接"],
  ["additions", "新增行"],
  ["deletions", "删除行"],
  ["total", "变更行"],
];

class ExportError extends Error {}

class HttpError extends ExportError {
  constructor(message, statusCode) {
    super(message);
    this.statusCode = statusCode;
  }
}

function loadEnvironment(envPath = path.resolve(process.cwd(), ".env")) {
  const environment = { ...process.env };
  if (!fs.existsSync(envPath)) return environment;

  const result = dotenv.config({ path: envPath, processEnv: environment, quiet: true });
  if (result.error) {
    throw new ExportError(`无法读取环境配置文件 ${envPath}：${result.error.message}`);
  }
  return environment;
}

function envValue(environment, ...names) {
  for (const name of names) {
    const value = String(environment[name] || "").trim();
    if (value) return value;
  }
  return undefined;
}

function envBoolean(environment, names, fallback = false) {
  const raw = envValue(environment, ...names);
  if (raw === undefined) return fallback;
  if (["1", "true", "yes", "on"].includes(raw.toLowerCase())) return true;
  if (["0", "false", "no", "off"].includes(raw.toLowerCase())) return false;
  throw new ExportError(`${names[0]} 必须是 true 或 false。`);
}

function parseRepository(repositoryUrl, apiUrl) {
  const value = String(repositoryUrl || "").trim();
  if (!value) throw new ExportError("仓库地址不能为空。");

  let detectedApiUrl;
  let projectPath;
  let repository;
  const scpMatch = value.match(/^(?:[^@/:]+@)?([^/:]+):(.+)$/);

  if (scpMatch && !value.includes("://")) {
    detectedApiUrl = `https://${scpMatch[1]}/api/v4`;
    projectPath = scpMatch[2];
  } else {
    try {
      repository = new URL(value.includes("://") ? value : `https://${value}`);
    } catch (_error) {
      throw new ExportError(`无法识别仓库地址：${repositoryUrl}`);
    }
    const isSsh = ["ssh:", "git+ssh:"].includes(repository.protocol.toLowerCase());
    detectedApiUrl = isSsh
      ? `https://${repository.hostname}/api/v4`
      : `${repository.protocol}//${repository.host}/api/v4`;
    projectPath = repository.pathname.replace(/^\/+/, "");
  }

  projectPath = projectPath.split("/-/", 1)[0].replace(/\/+$/, "");
  if (projectPath.endsWith(".git")) projectPath = projectPath.slice(0, -4);

  if (apiUrl && repository) {
    try {
      const api = new URL(apiUrl);
      const prefix = api.pathname.replace(/\/api\/v4\/?$/, "").replace(/^\/+|\/+$/g, "");
      if (prefix && api.hostname === repository.hostname) {
        if (projectPath === prefix) projectPath = "";
        else if (projectPath.startsWith(`${prefix}/`)) {
          projectPath = projectPath.slice(prefix.length + 1);
        }
      }
    } catch (_error) {
      throw new ExportError(`无法识别 API 地址：${apiUrl}`);
    }
  }

  try {
    projectPath = decodeURIComponent(projectPath);
  } catch (_error) {
    throw new ExportError(`仓库路径包含无效的 URL 编码：${projectPath}`);
  }
  if (!projectPath || !projectPath.includes("/")) {
    throw new ExportError(
      "仓库地址中需要包含命名空间和项目名，例如 https://gitlab.com/group/project。",
    );
  }

  return {
    apiUrl: String(apiUrl || detectedApiUrl).replace(/\/+$/, ""),
    projectId: projectPath,
  };
}

function parseRangeValue(value, isEnd) {
  const raw = String(value || "").trim();
  const dateMatch = raw.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  let parsed;

  if (dateMatch) {
    const [year, month, day] = dateMatch.slice(1).map(Number);
    parsed = isEnd
      ? new Date(year, month - 1, day, 23, 59, 59, 999)
      : new Date(year, month - 1, day, 0, 0, 0, 0);
    if (
      parsed.getFullYear() !== year ||
      parsed.getMonth() !== month - 1 ||
      parsed.getDate() !== day
    ) {
      throw new ExportError(`无法解析时间 ${JSON.stringify(value)}；日期不存在。`);
    }
  } else {
    const isoPattern =
      /^\d{4}-\d{2}-\d{2}[Tt ]\d{2}:\d{2}(?::\d{2}(?:\.\d{1,9})?)?(?:[Zz]|[+-]\d{2}:?\d{2})?$/;
    if (!isoPattern.test(raw)) {
      throw new ExportError(
        `无法解析时间 ${JSON.stringify(value)}；请使用 YYYY-MM-DD 或 ISO 8601 格式。`,
      );
    }
    parsed = new Date(raw.replace(" ", "T"));
  }

  if (Number.isNaN(parsed.getTime())) {
    throw new ExportError(`无法解析时间 ${JSON.stringify(value)}。`);
  }
  return parsed;
}

function sleep(milliseconds) {
  return new Promise((resolve) => setTimeout(resolve, milliseconds));
}

function promptHiddenToken(message = "GitLab Token（输入内容会隐藏）：") {
  return new Promise((resolve, reject) => {
    const input = process.stdin;
    const output = process.stderr;
    if (!input.isTTY || typeof input.setRawMode !== "function") {
      reject(new ExportError("当前终端不支持隐藏输入，请通过 GITLAB_TOKEN 环境变量提供 Token。"));
      return;
    }

    let value = "";
    const wasRaw = Boolean(input.isRaw);
    const cleanup = () => {
      input.removeListener("data", onData);
      input.setRawMode(wasRaw);
      input.pause();
    };
    const onData = (chunk) => {
      for (const character of chunk) {
        if (character === "\u0003") {
          cleanup();
          output.write("\n");
          reject(new ExportError("已取消输入 Token。"));
          return;
        }
        if (character === "\r" || character === "\n") {
          cleanup();
          output.write("\n");
          resolve(value.trim());
          return;
        }
        if (character === "\u0008" || character === "\u007f") {
          if (value) {
            value = value.slice(0, -1);
            output.write("\b \b");
          }
          continue;
        }
        if (character >= " ") {
          value += character;
          output.write("*");
        }
      }
    };

    output.write(message);
    input.setEncoding("utf8");
    input.setRawMode(true);
    input.resume();
    input.on("data", onData);
  });
}

function defaultRequester(targetUrl, headers, timeout, redirectsLeft = 3) {
  return new Promise((resolve, reject) => {
    const parsed = new URL(targetUrl);
    const transport = parsed.protocol === "http:" ? http : https;
    const request = transport.get(parsed, { headers }, (response) => {
      const redirect = response.headers.location;
      if (redirect && [301, 302, 303, 307, 308].includes(response.statusCode)) {
        response.resume();
        if (redirectsLeft <= 0) {
          reject(new ExportError("GitLab API 重定向次数过多。"));
          return;
        }
        const nextUrl = new URL(redirect, parsed);
        if (nextUrl.origin !== parsed.origin) {
          reject(new ExportError("GitLab API 重定向到了其他站点，已停止以保护 Token。"));
          return;
        }
        defaultRequester(nextUrl.href, headers, timeout, redirectsLeft - 1).then(resolve, reject);
        return;
      }

      const chunks = [];
      response.on("data", (chunk) => chunks.push(chunk));
      response.on("end", () => {
        resolve({
          statusCode: response.statusCode || 0,
          headers: response.headers,
          body: Buffer.concat(chunks).toString("utf8"),
        });
      });
    });
    request.setTimeout(timeout, () => {
      request.destroy(new Error(`请求超过 ${Math.round(timeout / 1000)} 秒未完成`));
    });
    request.on("error", reject);
  });
}

function responseMessage(body, fallback) {
  try {
    const payload = JSON.parse(body);
    const message = payload.message || payload.error;
    return typeof message === "object" ? JSON.stringify(message) : String(message || fallback);
  } catch (_error) {
    return fallback;
  }
}

class GitLabClient {
  constructor(apiUrl, token, options = {}) {
    this.apiUrl = apiUrl.replace(/\/+$/, "");
    this.token = token;
    this.timeout = options.timeout || DEFAULT_TIMEOUT;
    this.retries = options.retries ?? DEFAULT_RETRIES;
    this.requester = options.requester || defaultRequester;
    this.sleeper = options.sleeper || sleep;
  }

  async getJson(url) {
    const headers = { Accept: "application/json", "User-Agent": USER_AGENT };
    if (this.token) headers["PRIVATE-TOKEN"] = this.token;

    for (let attempt = 0; attempt <= this.retries; attempt += 1) {
      try {
        const response = await this.requester(url, headers, this.timeout);
        const retryable = response.statusCode === 429 || response.statusCode >= 500;
        if (retryable && attempt < this.retries) {
          const retryAfter = Number(response.headers["retry-after"]);
          const delay = Number.isFinite(retryAfter) && retryAfter >= 0
            ? retryAfter * 1000
            : 2 ** attempt * 1000;
          await this.sleeper(delay);
          continue;
        }
        if (response.statusCode < 200 || response.statusCode >= 300) {
          const hints = {
            401: "请检查 GITLAB_TOKEN 是否正确。",
            403: "当前 Token 没有读取该仓库的权限。",
            404: "请检查仓库地址；私有仓库还需要有效 Token。",
          };
          const detail = responseMessage(response.body, `HTTP ${response.statusCode}`);
          throw new HttpError(
            `GitLab API 请求失败（HTTP ${response.statusCode}）：${detail} ${hints[response.statusCode] || ""}`.trim(),
            response.statusCode,
          );
        }
        let payload;
        try {
          payload = JSON.parse(response.body);
        } catch (_error) {
          throw new ExportError("GitLab API 返回的内容不是有效 JSON。");
        }
        if (!Array.isArray(payload)) {
          throw new ExportError("GitLab API 返回了非预期的数据格式。");
        }
        return { payload, headers: response.headers };
      } catch (error) {
        if (error instanceof ExportError) throw error;
        if (attempt < this.retries) {
          await this.sleeper(2 ** attempt * 1000);
          continue;
        }
        throw new ExportError(`无法连接 GitLab：${error.message}`);
      }
    }
    throw new ExportError("GitLab API 请求失败。");
  }

  async listCommits(projectId, since, until, options = {}) {
    const endpoint = `${this.apiUrl}/projects/${encodeURIComponent(projectId)}/repository/commits`;
    const baseParams = {
      since: since.toISOString(),
      until: until.toISOString(),
      per_page: "100",
      with_stats: String(Boolean(options.withStats)),
    };
    if (options.allBranches) baseParams.all = "true";
    else if (options.ref) baseParams.ref_name = options.ref;

    const commits = [];
    let page = 1;
    while (true) {
      const query = new URLSearchParams({ ...baseParams, page: String(page) });
      const { payload, headers } = await this.getJson(`${endpoint}?${query}`);
      commits.push(...payload);

      const nextPage = String(headers["x-next-page"] || "").trim();
      if (nextPage) {
        page = Number(nextPage);
        if (!Number.isInteger(page) || page < 1) {
          throw new ExportError("GitLab API 返回了无效的分页信息。");
        }
      } else if (payload.length === 100) {
        page += 1;
      } else {
        break;
      }
    }
    return commits;
  }
}

function selectedColumns(includeStats) {
  return includeStats ? COLUMNS : COLUMNS.slice(0, -3);
}

function commitRow(commit, includeStats) {
  const stats = includeStats && commit.stats && typeof commit.stats === "object"
    ? commit.stats
    : {};
  return {
    short_id: commit.short_id || "",
    title: commit.title || "",
    author_name: commit.author_name || "",
    author_email: commit.author_email || "",
    authored_date: commit.authored_date || "",
    committer_name: commit.committer_name || "",
    committer_email: commit.committer_email || "",
    committed_date: commit.committed_date || "",
    id: commit.id || "",
    web_url: commit.web_url || "",
    additions: stats.additions ?? "",
    deletions: stats.deletions ?? "",
    total: stats.total ?? "",
  };
}

function escapeCsv(value) {
  const text = String(value ?? "");
  return /[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}

function writeCsv(output, commits, includeStats) {
  const columns = selectedColumns(includeStats);
  const lines = [columns.map(([, title]) => escapeCsv(title)).join(",")];
  for (const commit of commits) {
    const row = commitRow(commit, includeStats);
    lines.push(columns.map(([key]) => escapeCsv(row[key])).join(","));
  }
  fs.mkdirSync(path.dirname(output), { recursive: true });
  fs.writeFileSync(output, `\uFEFF${lines.join("\r\n")}\r\n`, "utf8");
}

function escapeMarkdown(value) {
  return String(value ?? "")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/[\r\n]/g, " ");
}

function writeMarkdown(output, commits, includeStats, metadata) {
  const columns = selectedColumns(includeStats);
  const lines = [
    "# GitLab 提交记录",
    "",
    `- 仓库：${metadata.repositoryUrl}`,
    `- 时间范围：${metadata.since.toISOString()} 至 ${metadata.until.toISOString()}`,
    `- 提交数量：${commits.length}`,
    "",
    `| ${columns.map(([, title]) => title).join(" | ")} |`,
    `| ${columns.map(() => "---").join(" | ")} |`,
  ];
  for (const commit of commits) {
    const row = commitRow(commit, includeStats);
    lines.push(`| ${columns.map(([key]) => escapeMarkdown(row[key])).join(" | ")} |`);
  }
  fs.mkdirSync(path.dirname(output), { recursive: true });
  fs.writeFileSync(output, `${lines.join("\n")}\n`, "utf8");
}

function padNumber(value) {
  return String(value).padStart(2, "0");
}

function formatLocalDate(value) {
  return [value.getFullYear(), padNumber(value.getMonth() + 1), padNumber(value.getDate())].join("-");
}

function formatLocalDateTime(value) {
  return `${formatLocalDate(value)} ${padNumber(value.getHours())}:${padNumber(value.getMinutes())}:${padNumber(value.getSeconds())}`;
}

function excelDate(value) {
  const parsed = new Date(value);
  return Number.isNaN(parsed.getTime()) ? String(value || "") : parsed;
}

function numericValue(value) {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : 0;
}

async function writeXlsx(output, commits, includeStats, metadata) {
  const columns = selectedColumns(includeStats);
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "GitLab Commit Exporter";
  workbook.created = metadata.exportedAt;
  workbook.modified = metadata.exportedAt;
  workbook.calcProperties.fullCalcOnLoad = true;

  const worksheet = workbook.addWorksheet(WORKSHEET_NAME, {
    properties: { defaultRowHeight: 20 },
    pageSetup: {
      orientation: "landscape",
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: { left: 0.25, right: 0.25, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 },
    },
    views: [{ state: "frozen", ySplit: HEADER_ROW, showGridLines: false }],
  });
  const lastColumn = worksheet.getColumn(columns.length).letter;

  worksheet.mergeCells(`A1:${lastColumn}1`);
  worksheet.getCell("A1").value = "GitLab 提交记录";
  worksheet.getCell("A1").font = { name: "Aptos Display", size: 20, bold: true, color: { argb: "FFFFFFFF" } };
  worksheet.getCell("A1").alignment = { vertical: "middle", horizontal: "left" };
  worksheet.getCell("A1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF16324F" } };
  worksheet.getRow(1).height = 38;

  worksheet.getCell("A2").value = "仓库";
  worksheet.mergeCells(`B2:${lastColumn}2`);
  worksheet.getCell("B2").value = metadata.repositoryUrl;
  worksheet.getCell("A3").value = "分支";
  worksheet.mergeCells("B3:D3");
  worksheet.getCell("B3").value = metadata.branch;
  worksheet.getCell("E3").value = "导出时间";
  worksheet.mergeCells(`F3:${lastColumn}3`);
  worksheet.getCell("F3").value = formatLocalDateTime(metadata.exportedAt);
  worksheet.getCell("A4").value = "时间范围";
  worksheet.mergeCells(`B4:${lastColumn}4`);
  worksheet.getCell("B4").value = `${formatLocalDateTime(metadata.since)} 至 ${formatLocalDateTime(metadata.until)}`;

  const labelCells = ["A2", "A3", "E3", "A4", "A5"];
  for (const address of labelCells) {
    const cell = worksheet.getCell(address);
    cell.font = { name: "Aptos", size: 10, bold: true, color: { argb: "FF334155" } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE8EEF3" } };
    cell.alignment = { vertical: "middle", horizontal: "center" };
  }
  for (const address of ["B2", "B3", "F3", "B4"]) {
    const cell = worksheet.getCell(address);
    cell.font = { name: "Aptos", size: 10, color: { argb: "FF1F2937" } };
    cell.alignment = { vertical: "middle", horizontal: "left" };
  }

  const firstDataRow = HEADER_ROW + 1;
  const lastDataRow = HEADER_ROW + commits.length;
  worksheet.getCell("A5").value = "提交数量";
  worksheet.getCell("B5").value = {
    formula: commits.length ? `COUNTA(A${firstDataRow}:A${lastDataRow})` : "0",
    result: commits.length,
  };
  worksheet.getCell("B5").numFmt = "#,##0";
  worksheet.getCell("B5").font = { name: "Aptos Display", size: 14, bold: true, color: { argb: "FF16324F" } };

  if (includeStats) {
    const summaries = [
      ["C5", "新增行", "D5", "additions", "FF166534", "FFEAF6EC"],
      ["E5", "删除行", "F5", "deletions", "FFB42318", "FFFDECEC"],
      ["G5", "变更行", "H5", "total", "FFB54708", "FFFFF4E5"],
    ];
    for (const [labelAddress, label, valueAddress, key, fontColor, fillColor] of summaries) {
      const labelCell = worksheet.getCell(labelAddress);
      labelCell.value = label;
      labelCell.font = { name: "Aptos", size: 10, bold: true, color: { argb: "FF334155" } };
      labelCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE8EEF3" } };
      labelCell.alignment = { vertical: "middle", horizontal: "center" };

      const total = commits.reduce((sum, commit) => sum + numericValue(commitRow(commit, true)[key]), 0);
      const columnIndex = columns.findIndex(([columnKey]) => columnKey === key) + 1;
      const columnLetter = worksheet.getColumn(columnIndex).letter;
      const formula = commits.length ? `SUM(${columnLetter}${firstDataRow}:${columnLetter}${lastDataRow})` : "0";
      const valueCell = worksheet.getCell(valueAddress);
      valueCell.value = { formula, result: total };
      valueCell.numFmt = "#,##0";
      valueCell.font = { name: "Aptos Display", size: 14, bold: true, color: { argb: fontColor } };
      valueCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: fillColor } };
      valueCell.alignment = { vertical: "middle", horizontal: "right" };
    }
  }
  worksheet.getRow(5).height = 28;

  const header = worksheet.getRow(HEADER_ROW);
  header.values = columns.map(([, title]) => title);
  header.height = 30;
  header.eachCell((cell) => {
    cell.font = { name: "Aptos", size: 10, bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0F766E" } };
    cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
    cell.border = { bottom: { style: "medium", color: { argb: "FF0B5D56" } } };
  });

  for (const commit of commits) {
    const values = commitRow(commit, includeStats);
    const row = worksheet.addRow(columns.map(([key]) => {
      if (["authored_date", "committed_date"].includes(key)) return excelDate(values[key]);
      if (["additions", "deletions", "total"].includes(key)) return numericValue(values[key]);
      return values[key];
    }));
    row.height = 26;
    row.font = { name: "Aptos", size: 10, color: { argb: "FF1F2937" } };
    row.alignment = { vertical: "middle" };

    if (row.number % 2 === 1) {
      row.eachCell((cell) => {
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF7FAFC" } };
      });
    }
    row.eachCell((cell) => {
      cell.border = { bottom: { style: "hair", color: { argb: "FFD7DEE7" } } };
    });

    for (const key of ["authored_date", "committed_date"]) {
      const index = columns.findIndex(([columnKey]) => columnKey === key) + 1;
      const cell = row.getCell(index);
      cell.numFmt = "yyyy-mm-dd hh:mm:ss";
      cell.alignment = { vertical: "middle", horizontal: "center" };
    }
    for (const key of ["additions", "deletions", "total"]) {
      const index = columns.findIndex(([columnKey]) => columnKey === key) + 1;
      if (index > 0) {
        const cell = row.getCell(index);
        cell.numFmt = "#,##0";
        cell.alignment = { vertical: "middle", horizontal: "right" };
      }
    }

    const shortShaCell = row.getCell(1);
    const shortSha = String(values.short_id || "");
    shortShaCell.value = /^\d+[eE]\d+$/.test(shortSha)
      ? { richText: [{ text: shortSha }] }
      : shortSha;
    shortShaCell.numFmt = "@";
    shortShaCell.font = { name: "Consolas", size: 10, bold: true, color: { argb: "FF1D4E67" } };

    const fullShaIndex = columns.findIndex(([key]) => key === "id") + 1;
    row.getCell(fullShaIndex).numFmt = "@";
    row.getCell(fullShaIndex).font = { name: "Consolas", size: 9, color: { argb: "FF475569" } };
    const linkIndex = columns.findIndex(([key]) => key === "web_url") + 1;
    if (values.web_url) {
      const linkCell = row.getCell(linkIndex);
      linkCell.value = { text: "查看", hyperlink: values.web_url, tooltip: values.web_url };
      linkCell.font = { name: "Aptos", size: 10, color: { argb: "FF0563C1" }, underline: true };
      linkCell.alignment = { vertical: "middle", horizontal: "center" };
    }
  }

  const columnWidths = {
    short_id: 13,
    title: 44,
    author_name: 18,
    author_email: 30,
    authored_date: 22,
    committer_name: 18,
    committer_email: 30,
    committed_date: 22,
    id: 43,
    web_url: 11,
    additions: 12,
    deletions: 12,
    total: 12,
  };
  columns.forEach(([key], index) => {
    const column = worksheet.getColumn(index + 1);
    column.width = columnWidths[key];
  });
  worksheet.getColumn(columns.findIndex(([key]) => key === "title") + 1).alignment = {
    vertical: "middle",
    horizontal: "left",
    wrapText: true,
  };
  worksheet.autoFilter = `A${HEADER_ROW}:${lastColumn}${Math.max(HEADER_ROW, lastDataRow)}`;
  worksheet.pageSetup.printTitlesRow = `1:${HEADER_ROW}`;
  worksheet.headerFooter.oddFooter = "&LGitLab Commit Exporter&C第 &P / &N 页&R&F";

  fs.mkdirSync(path.dirname(output), { recursive: true });
  await workbook.xlsx.writeFile(output);
}

function helpText() {
  return `GitLab 提交记录导出器（Node.js）

用法：
  pnpm export
  node gitlab_commits.js [仓库地址] [选项]

不带参数时读取当前目录的 .env：
  GIT_LAB_TOKEN、GIT_LAB_URL、GIT_BRANCH、START_DATE、END_DATE

选项：
  --since <时间>       开始日期或 ISO 8601 时间
  --until <时间>       结束日期或 ISO 8601 时间
  --ref <名称>         分支、标签或提交 SHA；默认使用项目默认分支
  --all-branches       拉取所有分支可达的提交
  --with-stats         包含新增、删除和总变更行数
  --no-stats           不包含代码行数统计
  --format <格式>      xlsx、csv 或 markdown，默认 xlsx
  --output, -o <路径>  输出文件路径
  --api-url <地址>     覆盖 API 地址，例如 https://gitlab.example.com/api/v4
  --token-env <名称>   指定其他 Token 环境变量名
  --timeout <秒>       单次请求超时，默认 30
  --help, -h           显示帮助
`;
}

function parseArgs(argv, environment = process.env) {
  const valueOptions = new Map([
    ["--since", "since"],
    ["--until", "until"],
    ["--ref", "ref"],
    ["--format", "format"],
    ["--output", "output"],
    ["-o", "output"],
    ["--api-url", "apiUrl"],
    ["--token-env", "tokenEnv"],
    ["--timeout", "timeout"],
  ]);
  const flagOptions = new Map([
    ["--all-branches", "allBranches"],
    ["--with-stats", "withStats"],
    ["--no-stats", "noStats"],
    ["--help", "help"],
    ["-h", "help"],
  ]);
  const result = { timeout: 30 };
  const positional = [];

  for (let index = 0; index < argv.length; index += 1) {
    const argument = argv[index];
    if (valueOptions.has(argument)) {
      if (index + 1 >= argv.length || argv[index + 1].startsWith("--")) {
        throw new ExportError(`${argument} 缺少参数值。`);
      }
      result[valueOptions.get(argument)] = argv[++index];
    } else if (flagOptions.has(argument)) {
      result[flagOptions.get(argument)] = true;
    } else if (argument.startsWith("-")) {
      throw new ExportError(`未知参数：${argument}`);
    } else {
      positional.push(argument);
    }
  }

  if (result.help) return result;
  if (positional.length > 1) throw new ExportError("只能提供一个 GitLab 仓库地址。");
  result.repository = positional[0] || envValue(environment, "GIT_LAB_URL", "GITLAB_URL");
  result.since = result.since || envValue(environment, "START_DATE", "GITLAB_START_DATE");
  result.until = result.until || envValue(environment, "END_DATE", "GITLAB_END_DATE");
  result.ref = result.ref || envValue(environment, "GIT_BRANCH", "GITLAB_BRANCH");
  result.apiUrl = result.apiUrl || envValue(environment, "GIT_LAB_API_URL", "GITLAB_API_URL");
  result.format = String(result.format || envValue(environment, "EXPORT_FORMAT") || "xlsx").toLowerCase();
  result.output = result.output || envValue(environment, "EXPORT_FILE");
  result.allBranches = Boolean(result.allBranches) || envBoolean(environment, ["GIT_ALL_BRANCHES"], false);
  result.withStats = result.noStats
    ? false
    : Boolean(result.withStats) || envBoolean(environment, ["WITH_STATS", "GIT_WITH_STATS"], true);

  if (!result.repository) {
    throw new ExportError("缺少仓库地址，请在 .env 中设置 GIT_LAB_URL。");
  }
  if (!result.since || !result.until) {
    throw new ExportError("缺少导出时间，请在 .env 中设置 START_DATE 和 END_DATE。");
  }
  if (result.ref && result.allBranches) {
    throw new ExportError("--ref 与 --all-branches 不能同时使用。");
  }
  if (!["xlsx", "csv", "markdown"].includes(result.format)) {
    throw new ExportError("--format 只支持 xlsx、csv 或 markdown。");
  }
  result.timeout = Number(result.timeout);
  if (!Number.isFinite(result.timeout) || result.timeout <= 0) {
    throw new ExportError("--timeout 必须是大于 0 的秒数。");
  }
  return result;
}

function outputPath(value, format, exportedAt = new Date(), exportDirectory = DEFAULT_EXPORT_DIRECTORY) {
  const extensions = { xlsx: ".xlsx", csv: ".csv", markdown: ".md" };
  const extension = extensions[format];
  if (value) return path.resolve(path.extname(value) ? value : `${value}${extension}`);
  return path.resolve(exportDirectory, `${formatLocalDate(exportedAt)}${extension}`);
}

async function run(argv = process.argv.slice(2), dependencies = {}) {
  try {
    const environment = dependencies.environment || loadEnvironment(dependencies.envPath);
    const args = parseArgs(argv, environment);
    if (args.help) {
      process.stdout.write(helpText());
      return 0;
    }
    const repository = parseRepository(args.repository, args.apiUrl);
    const since = parseRangeValue(args.since, false);
    const until = parseRangeValue(args.until, true);
    if (since > until) throw new ExportError("开始时间不能晚于结束时间。");

    const createClient = dependencies.createClient || ((token) => new GitLabClient(
      repository.apiUrl,
      token,
      { timeout: args.timeout * 1000 },
    ));
    const configuredToken = args.tokenEnv
      ? envValue(environment, args.tokenEnv)
      : envValue(environment, "GIT_LAB_TOKEN", "GITLAB_TOKEN");
    let client = createClient(configuredToken);
    let commits;
    try {
      commits = await client.listCommits(repository.projectId, since, until, args);
    } catch (error) {
      const canPrompt = error instanceof HttpError && error.statusCode === 401
        && (process.stdin.isTTY || dependencies.promptToken);
      if (!canPrompt) throw error;
      console.error("GitLab 需要有效 Token，请输入后自动重试。Token 不会写入文件。 ");
      const askForToken = dependencies.promptToken || promptHiddenToken;
      const token = await askForToken();
      if (!token) throw new ExportError("未输入 Token，已取消导出。");
      client = createClient(token);
      commits = await client.listCommits(repository.projectId, since, until, args);
    }
    const exportedAt = dependencies.now || new Date();
    const exportDirectory = envValue(environment, "EXPORT_DIRECTORY") || DEFAULT_EXPORT_DIRECTORY;
    const destination = outputPath(args.output, args.format, exportedAt, exportDirectory);
    if (args.format === "csv") writeCsv(destination, commits, args.withStats);
    else if (args.format === "markdown") {
      writeMarkdown(destination, commits, args.withStats, {
        repositoryUrl: args.repository,
        since,
        until,
      });
    } else {
      await writeXlsx(destination, commits, args.withStats, {
        repositoryUrl: args.repository,
        branch: args.allBranches ? "所有分支" : (args.ref || "项目默认分支"),
        since,
        until,
        exportedAt,
      });
    }
    console.log(`已导出 ${commits.length} 条提交记录：${destination}`);
    return 0;
  } catch (error) {
    console.error(`错误：${error.message}`);
    return 1;
  }
}

module.exports = {
  ExportError,
  GitLabClient,
  HttpError,
  commitRow,
  envBoolean,
  envValue,
  escapeCsv,
  escapeMarkdown,
  formatLocalDate,
  formatLocalDateTime,
  loadEnvironment,
  outputPath,
  parseArgs,
  parseRangeValue,
  parseRepository,
  promptHiddenToken,
  run,
  selectedColumns,
  writeCsv,
  writeMarkdown,
  writeXlsx,
};

if (require.main === module) {
  run().then((exitCode) => {
    process.exitCode = exitCode;
  });
}
