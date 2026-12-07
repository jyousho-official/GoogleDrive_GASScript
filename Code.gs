/**
 * サークル共有ドライブ：放置資料監査 v1.0
 *
 * 【読み取り】共有ドライブのメタデータ（Drive API v3）
 * 【書き込み】00フォルダ内の「警告一覧」シートのみ（Sheets API v4）
 * 【絶対に行わない】Driveファイル・フォルダ・共有権限の変更
 *
 * 次期幹事へ：最初に HANDOVER.md を読み、CONFIG の4種類のIDを確認してください。
 * 意図的に初期値を空欄にし、設定するまで実行できない設計です。
 * 本ファイル内に Drive.Files.update/delete や Permissions の変更処理を追加しないでください。
 */
const CONFIG = Object.freeze({
  SHARED_DRIVE_ID: "", // 公式共有ドライブのID
  ACTIVITIES_FOLDER_ID: "", // 01_班活動 のID
  TEMP_FOLDER_ID: "", // 90_一時アップロード のID
  ARCHIVE_FOLDER_ID: "", // 99_アーカイブ のID
  SPREADSHEET_ID: "", // 00 内の放置ファイル警告一覧スプレッドシートID
  SHEET_NAME: "警告一覧",
  TIMEZONE: "Asia/Tokyo",
  // 元から存在する5班のフォルダだけを班フォルダとして扱う。
  TEAM_NAMES: ["プログラミング班", "音楽班", "イラスト班", "CG班", "動画班"],
  MAX_ITEMS: 15000, // 異常に大量のデータ取得時は誤更新を避けるため中止
  MAX_WARNINGS: 5000, // 書き込み量の安全上限
});

const FOLDER_MIME = "application/vnd.google-apps.folder";
const SHORTCUT_MIME = "application/vnd.google-apps.shortcut";
const HEADERS = [
  "初回検出日時",
  "最終確認日時",
  "対象名",
  "保存場所",
  "警告種別",
  "経過日数",
  "警告内容",
  "対象URL",
  "対象ID",
  "警告キー",
];

/** 毎朝のトリガーから実行される唯一の入口。 */
function auditDrive() {
  // スプレッドシートや Drive を読み取る前に並列実行を抑止。
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) {
    throw new Error(
      "別の監査が実行中のため中断しました。警告一覧は変更していません。",
    );
  }
  try {
    validateConfig_();
    const now = new Date();
    const items = listAllItems_(); // 完全取得できなければ throw
    const byId = new Map(items.map((x) => [x.id, x]));
    validateRoots_(byId); // IDを取り違えたら処理中断
    const warnings = generateWarnings_(byId, now);
    if (warnings.length > CONFIG.MAX_WARNINGS) {
      throw new Error("警告件数が安全上限を超えました。シートを更新せず停止。");
    }
    updateWarningSheet_(warnings, now); // Driveではなく警告シートだけ変更
    console.log(
      `監査成功: 取得 ${items.length} 件、警告 ${warnings.length} 件`,
    );
  } catch (e) {
    // 例外を握りつぶすと時間主導トリガーの失敗通知が届かないため再送出する。
    console.error(e && e.stack ? e.stack : e);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

/** 初回導入時に公式アカウントで一度だけ実行。手動テスト後に実行すること。 */
function installDailyTrigger() {
  validateConfig_();
  // 「このユーザーが作った」本プロジェクトのauditDriveトリガーを置き換える。
  // 他のユーザーが作成したトリガーはこの関数からは管理できない。
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === "auditDrive")
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("auditDrive")
    .timeBased()
    .atHour(4)
    .nearMinute(0)
    .everyDays(1)
    .inTimezone(CONFIG.TIMEZONE)
    .create();
}

/** 設定の未入力・明白な誤設定を検出。 */
function validateConfig_() {
  const ids = [
    CONFIG.SHARED_DRIVE_ID,
    CONFIG.ACTIVITIES_FOLDER_ID,
    CONFIG.TEMP_FOLDER_ID,
    CONFIG.ARCHIVE_FOLDER_ID,
    CONFIG.SPREADSHEET_ID,
  ];
  if (ids.some((id) => !id || !String(id).trim())) {
    throw new Error("CONFIG のIDが未設定です。HANDOVER.mdを参照してください。");
  }
  if (new Set(ids).size !== ids.length) {
    throw new Error("CONFIG に同じIDが重複しています。");
  }
}

/** 共有ドライブ内のメタデータを全件取得する。途中失敗ならシートへ書かない。 */
function listAllItems_() {
  const result = [];
  let pageToken;
  do {
    const page = Drive.Files.list({
      corpora: "drive",
      driveId: CONFIG.SHARED_DRIVE_ID,
      supportsAllDrives: true,
      includeItemsFromAllDrives: true,
      q: "trashed = false",
      fields:
        "nextPageToken,incompleteSearch,files(id,name,mimeType,parents,createdTime,modifiedTime,webViewLink)",
      pageSize: 1000,
      pageToken: pageToken,
    });
    if (page.incompleteSearch)
      throw new Error("Drive APIの検索結果が不完全です。");
    result.push(...(page.files || []));
    if (result.length > CONFIG.MAX_ITEMS)
      throw new Error("取得件数が安全上限を超えました。");
    pageToken = page.nextPageToken;
  } while (pageToken);
  return result;
}

/** 監査対象のフォルダが存在し、共有ドライブ直下にあることを確認。 */
function validateRoots_(byId) {
  for (const [label, id] of [
    ["班活動", CONFIG.ACTIVITIES_FOLDER_ID],
    ["一時アップロード", CONFIG.TEMP_FOLDER_ID],
    ["アーカイブ", CONFIG.ARCHIVE_FOLDER_ID],
  ]) {
    const item = byId.get(id);
    if (
      !item ||
      item.mimeType !== FOLDER_MIME ||
      !(item.parents || []).includes(CONFIG.SHARED_DRIVE_ID)
    ) {
      throw new Error(
        `${label} のフォルダIDが見つからないか、ルート直下にありません。`,
      );
    }
  }
}

/**
 * 基準日を日本時間の暦でNか月前へ戻す。月末は当該月の最終日に丸める。
 * 例: 8月31日 → (6か月前) 2月末。
 */
function monthsAgoJst_(now, months) {
  const y = Number(Utilities.formatDate(now, CONFIG.TIMEZONE, "yyyy"));
  const m = Number(Utilities.formatDate(now, CONFIG.TIMEZONE, "M"));
  const d = Number(Utilities.formatDate(now, CONFIG.TIMEZONE, "d"));
  const h = Number(Utilities.formatDate(now, CONFIG.TIMEZONE, "H"));
  const min = Number(Utilities.formatDate(now, CONFIG.TIMEZONE, "m"));
  const sec = Number(Utilities.formatDate(now, CONFIG.TIMEZONE, "s"));
  const firstTarget = new Date(Date.UTC(y, m - 1 - months, 1));
  const yy = firstTarget.getUTCFullYear(),
    mm = firstTarget.getUTCMonth();
  const lastDay = new Date(Date.UTC(yy, mm + 1, 0)).getUTCDate();
  return new Date(Date.UTC(yy, mm, Math.min(d, lastDay), h - 9, min, sec));
}

function generateWarnings_(byId, now) {
  const children = new Map();
  for (const x of byId.values()) {
    for (const pid of x.parents || []) {
      if (!children.has(pid)) children.set(pid, []);
      children.get(pid).push(x);
    }
  }
  const warnings = [];
  const sixMonths = monthsAgoJst_(now, 6).getTime();
  const fourYears = monthsAgoJst_(now, 48).getTime();
  const twoWeeks = now.getTime() - 14 * 24 * 60 * 60 * 1000;

  const isRealFile = (x) =>
    x.mimeType !== FOLDER_MIME && x.mimeType !== SHORTCUT_MIME;
  const pathFor = (x) => {
    const names = [x.name];
    let cur = x,
      seen = new Set([x.id]);
    while ((cur.parents || []).length) {
      const parentId = cur.parents[0];
      if (parentId === CONFIG.SHARED_DRIVE_ID) break;
      const p = byId.get(parentId);
      if (!p || seen.has(parentId))
        throw new Error("フォルダツリーが不正または不完全です。");
      seen.add(parentId);
      names.unshift(p.name);
      cur = p;
    }
    return names.join("/");
  };
  function warn(item, code, baseTime, message) {
    if (!baseTime || !Number.isFinite(new Date(baseTime).getTime())) {
      throw new Error(`${item.name} の日時メタデータが欠落しています。`);
    }
    warnings.push({
      key: `${item.id}:${code}`,
      id: item.id,
      code,
      name: item.name,
      path: pathFor(item),
      days: Math.floor(
        (now.getTime() - new Date(baseTime).getTime()) / 86400000,
      ),
      message,
      url:
        item.webViewLink ||
        `https://drive.google.com/open?id=${encodeURIComponent(item.id)}`,
    });
  }

  // サブツリー内の「実体ファイル数」「実体ファイルの最新更新日時」を算出。
  // ショートカットは実体ファイルとして数えない。
  // 空フォルダの途中階層も検出できるよう、各フォルダの集計をメモ化。
  const memo = new Map();
  const visiting = new Set();
  function aggregate(folder) {
    if (memo.has(folder.id)) return memo.get(folder.id);
    if (visiting.has(folder.id))
      throw new Error("フォルダ循環を検出しました。");
    visiting.add(folder.id);
    let count = 0,
      latest = null;
    for (const x of children.get(folder.id) || []) {
      if (x.mimeType === FOLDER_MIME) {
        const sub = aggregate(x);
        count += sub.count;
        if (sub.latest !== null)
          latest = Math.max(latest ?? sub.latest, sub.latest);
      } else if (isRealFile(x)) {
        const t = new Date(x.modifiedTime).getTime();
        if (!Number.isFinite(t)) throw new Error(`更新日時が不正: ${x.name}`);
        count++;
        latest = Math.max(latest ?? t, t);
      }
    }
    visiting.delete(folder.id);
    const data = { count, latest };
    memo.set(folder.id, data);
    return data;
  }

  // 01：班フォルダそのものは対象外。班直下の作品フォルダごとに期間警告1件。
  const teams = (children.get(CONFIG.ACTIVITIES_FOLDER_ID) || []).filter(
    (x) => x.mimeType === FOLDER_MIME && CONFIG.TEAM_NAMES.includes(x.name),
  );
  if (
    teams.length !== CONFIG.TEAM_NAMES.length ||
    new Set(teams.map((x) => x.name)).size !== CONFIG.TEAM_NAMES.length
  ) {
    throw new Error(
      "5班のフォルダ構造が想定と異なります。フォルダを確認してください。",
    );
  }
  function warnEmptyDescendants(folder) {
    for (const child of children.get(folder.id) || []) {
      if (child.mimeType !== FOLDER_MIME) continue;
      if (aggregate(child).count === 0) {
        warn(
          child,
          "EMPTY_FOLDER",
          child.createdTime,
          "空フォルダです。削除してください。",
        );
      }
      warnEmptyDescendants(child);
    }
  }
  for (const team of teams) {
    for (const project of children.get(team.id) || []) {
      if (project.mimeType !== FOLDER_MIME) continue; // 班直下の単体ファイルは期間警告対象外
      const info = aggregate(project);
      if (info.count === 0) {
        warn(
          project,
          "EMPTY_FOLDER",
          project.createdTime,
          "空フォルダです。削除してください。",
        );
      } else if (info.latest <= sixMonths) {
        warn(
          project,
          "STALE_PROJECT",
          new Date(info.latest),
          "6か月以上更新されていません。アーカイブへ移動するか削除してください。",
        );
      }
      warnEmptyDescendants(project);
    }
    // 班直下に空の「作品以外」のフォルダがあっても同様に対象となる。
  }

  // 90・99：フォルダ単位は自分の作成日時、ファイル単位も自分の作成日時。
  // ただし空フォルダには期間警告を重ねない。
  function visitAgeArea(rootId, threshold, code, message) {
    function recurse(parentId) {
      for (const item of children.get(parentId) || []) {
        if (item.mimeType === FOLDER_MIME) {
          if (!Number.isFinite(new Date(item.createdTime).getTime())) {
            throw new Error(`作成日時が不正: ${item.name}`);
          }
          if (aggregate(item).count === 0) {
            warn(
              item,
              "EMPTY_FOLDER",
              item.createdTime,
              "空フォルダです。削除してください。",
            );
          } else if (new Date(item.createdTime).getTime() <= threshold) {
            warn(item, code, item.createdTime, message);
          }
          recurse(item.id);
        } else if (
          isRealFile(item) &&
          new Date(item.createdTime).getTime() <= threshold
        ) {
          warn(item, code, item.createdTime, message);
        } else if (
          isRealFile(item) &&
          !Number.isFinite(new Date(item.createdTime).getTime())
        ) {
          throw new Error(`作成日時が不正: ${item.name}`);
        }
      }
    }
    recurse(rootId);
  }
  visitAgeArea(
    CONFIG.TEMP_FOLDER_ID,
    twoWeeks,
    "TEMP_EXPIRED",
    "作成から14日以上経過しています。正式な保存先へ移動するか削除してください。",
  );
  visitAgeArea(
    CONFIG.ARCHIVE_FOLDER_ID,
    fourYears,
    "ARCHIVE_EXPIRED",
    "作成から4年以上経過しています。保存の必要性を確認し、不要なら削除してください。",
  );
  return warnings;
}

/**
 * スプレッドシートの警告一覧のみ更新。
 * 既存行の順序を原則維持し、新規警告は末尾に追加する。
 * 行増減・セル更新は Sheets API の一つの batchUpdate で原子的に反映。
 */
function updateWarningSheet_(warnings, now) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet)
    throw new Error(
      `「${CONFIG.SHEET_NAME}」シートがありません。初期設定を確認してください。`,
    );
  const raw = sheet.getDataRange().getValues();
  // 1行目を誤って消した場合は勝手に修復せず、状態を確認してほしいため中断。
  if (raw.length && raw[0].some((v, i) => String(v) !== HEADERS[i])) {
    throw new Error(
      "警告一覧の見出し行が異なります。シートの内容を確認してください。",
    );
  }
  const old = new Map();
  const order = [];
  for (const row of raw.slice(1)) {
    const key = String(row[9] || "");
    if (!key) continue; // 手動追加した空行などは正規の警告行とはみなさない
    if (old.has(key)) throw new Error(`警告キーが重複しています: ${key}`);
    old.set(key, row);
    order.push(key);
  }
  const next = new Map(warnings.map((w) => [w.key, w]));
  if (next.size !== warnings.length)
    throw new Error("新しい警告に重複キーがあります。");
  const keys = order.filter((k) => next.has(k));
  for (const k of next.keys()) if (!old.has(k)) keys.push(k);
  const stamp = Utilities.formatDate(
    now,
    CONFIG.TIMEZONE,
    "yyyy-MM-dd HH:mm:ss",
  );
  const rows = [HEADERS];
  for (const k of keys) {
    const w = next.get(k);
    const previous = old.get(k);
    const firstSeen = previous && previous[0] ? String(previous[0]) : stamp;
    rows.push([
      firstSeen,
      stamp,
      w.name,
      w.path,
      w.code,
      w.days,
      w.message,
      w.url,
      w.id,
      w.key,
    ]);
  }

  // Sheets API Advanced Service を有効化すること。
  const grid = sheet.getMaxRows();
  const required = rows.length;
  const requests = [];
  if (required > grid) {
    requests.push({
      appendDimension: {
        sheetId: sheet.getSheetId(),
        dimension: "ROWS",
        length: required - grid,
      },
    });
  }
  const cellRows = rows.map((row) => ({
    values: row.map((value) => ({
      userEnteredValue:
        typeof value === "number"
          ? { numberValue: value }
          : { stringValue: String(value) },
    })),
  }));
  requests.push({
    updateCells: {
      start: { sheetId: sheet.getSheetId(), rowIndex: 0, columnIndex: 0 },
      rows: cellRows,
      fields: "userEnteredValue",
    },
  });
  if (grid > required) {
    requests.push({
      deleteDimension: {
        range: {
          sheetId: sheet.getSheetId(),
          dimension: "ROWS",
          startIndex: required,
          endIndex: grid,
        },
      },
    });
  }
  // すべての変更は一つの Sheets API 呼び出しで成功/失敗が決まる。
  Sheets.Spreadsheets.batchUpdate({ requests }, CONFIG.SPREADSHEET_ID);
}
