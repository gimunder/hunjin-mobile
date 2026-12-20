/**
 * ============================================================================
 * 粉じん 現場入力（スマホPWA）対応 Googleスプレッドシート連携スクリプト
 * Format: sankei_dust_field_v1
 * ============================================================================
 * 【初回セットアップ手順】
 * 1. 新規Googleスプレッドシートを開き、「拡張機能」→「Apps Script」を開く
 * 2. デフォルトのコードをすべて消し、このコードを貼り付けて保存（Ctrl+S）
 * 3. スプレッドシートに戻ってページを再読み込み
 * 4. 上部メニュー「粉じん現場データ」→「1. シート初期構築・見出し作成」を実行
 * 5. Apps Script画面の右上「デプロイ」→「新しいデプロイ」
 *    - 種類：ウェブアプリ
 *    - 次のユーザーとして実行：自分
 *    - アクセスできるユーザー：全員
 * 6. 発行されたウェブアプリURLを「設定」シートのB3セルに貼り付け
 * 7. メニュー「粉じん現場データ」→「2. スマホ設定用URLを発行（コピー）」を実行し、
 *    スマホでそのURLを開けば1タップで連携設定が完了します。
 * ============================================================================
 */

// 初期合言葉（「設定」シートB2セルを編集すれば、再デプロイ不要で変更できます）
const DEFAULT_PASSCODE = "sankei2026";

// スマホPWAの公開ベースURL（「設定」シートB4セルで変更可能）
const DEFAULT_MOBILE_URL = "https://gimunder.github.io/hunjin-mobile/";

// シート名定義
const SHEET_LIST = "現場データ一覧";
const SHEET_POINTS = "測定点明細";
const SHEET_ARCHIVE = "アーカイブ";
const SHEET_CONFIG = "設定";

// ステータス定義
const STATUS_PENDING = "未取込";
const STATUS_IMPORTED = "取込済";
const STATUS_HOLD = "保留";

// 現場データ一覧の列見出し（45列）
const LIST_HEADERS = [
  "状態",                 // 1 (A)
  "送信日時",             // 2 (B)
  "取込日時",             // 3 (C)
  "現場ID",               // 4 (D)
  "測定日",               // 5 (E)
  "受付番号",             // 6 (F)
  "顧客名（事業場名）",    // 7 (G)
  "現場・工場名",          // 8 (H)
  "単位作業場所名",        // 9 (I)
  "屋内・屋外",           // 10 (J)
  "測定者",               // 11 (K)
  "併行用粉じん計",        // 12 (L)
  "A・B用粉じん計",       // 13 (M)
  "K値方式",              // 14 (N)
  "併行カウント",          // 15 (O)
  "併行時間(分)",         // 16 (P)
  "吸引流量(L/min)",      // 17 (Q)
  "吸引空気量(㎥)",       // 18 (R)
  "併行相対濃度(cpm)",    // 19 (S)
  "A測定点数",            // 20 (T)
  "A平均cpm",             // 21 (U)
  "A最大cpm",             // 22 (V)
  "A測定内訳",            // 23 (W)
  "B測定実施",            // 24 (X)
  "B最大cpm",             // 25 (Y)
  "B測定内訳",            // 26 (Z)
  "天気",                 // 27 (AA)
  "温度(℃)",             // 28 (AB)
  "相対湿度(%)",          // 29 (AC)
  "気流最小(m/s)",        // 30 (AD)
  "気流最大(m/s)",        // 31 (AE)
  "A開始",                // 32 (AF)
  "A終了",                // 33 (AG)
  "A所要(分)",            // 34 (AH)
  "B開始",                // 35 (AI)
  "B終了",                // 36 (AJ)
  "B所要(分)",            // 37 (AK)
  "面積合計(㎡)",         // 38 (AL)
  "面積内訳",             // 39 (AM)
  "作業工程・発じん源",    // 40 (AN)
  "局排・全体換気",        // 41 (AO)
  "気流・開口部",          // 42 (AP)
  "周囲の影響",           // 43 (AQ)
  "測定点特記事項",        // 44 (AR)
  "生JSON"                // 45 (AS)
];

// 測定点明細の列見出し（12列）
const POINT_HEADERS = [
  "現場ID",               // 1 (A)
  "送信日時",             // 2 (B)
  "測定日",               // 3 (C)
  "顧客名",               // 4 (D)
  "単位作業場所名",        // 5 (E)
  "屋内・屋外",           // 6 (F)
  "測定区分",             // 7 (G)
  "測定点",               // 8 (H)
  "カウント",             // 9 (I)
  "時間(分)",             // 10 (J)
  "相対濃度(cpm)",        // 11 (K)
  "質量濃度(mg/㎥)"       // 12 (L)
];

const COL_STATUS = 1;
const COL_SUBMITTED_AT = 2;
const COL_IMPORTED_AT = 3;
const COL_FIELD_ID = 4;
const COL_RAW_JSON = LIST_HEADERS.length;
const ARCHIVE_HEADERS = LIST_HEADERS.concat(["アーカイブ日時"]);

/* ============================================================================
 * スプレッドシート起動時メニュー登録
 * ========================================================================== */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("粉じん現場データ")
    .addItem("1. シート初期構築・見出し作成", "setupSheetsInteractive")
    .addItem("2. スマホ設定用URLを発行（コピー）", "showMobileSetupUrlDialog")
    .addSeparator()
    .addItem("選択行を「取込済」にする", "markSelectedRowsImported")
    .addItem("選択行を「未取込」に戻す", "markSelectedRowsPending")
    .addItem("選択行の貼付テキスト([DUST_FIELD_V1])を表示", "showSelectedRowShareText")
    .addSeparator()
    .addItem("「取込済」の現場をまとめてアーカイブ", "archiveImportedRows")
    .addItem("選択行をアーカイブへ移動", "archiveSelectedRows")
    .addItem("アーカイブから選択行を一覧へ戻す（復元）", "restoreSelectedArchiveRows")
    .addSeparator()
    .addItem("測定点明細シートを一覧から再生成", "rebuildPointDetailsFromList")
    .addItem("テストデータを1件投入（動作確認）", "insertSampleTestData")
    .addToUi();
}

/* ============================================================================
 * Webアプリ エンドポイント（スマホPWA ＆ PC報告書アプリ共通）
 * ========================================================================== */

/**
 * GET リクエスト処理
 * - ?action=ping&key=合言葉 : 接続テスト・未取込/総件数取得（スマホPWA標準対応）
 * - ?action=list&key=合言葉&status=pending|imported|all : 現場データ一覧取得（PCアプリ連携用）
 */
function doGet(e) {
  try {
    ensureSheetsExist_();
    const params = (e && e.parameter) || {};
    const action = String(params.action || "ping").trim();
    const key = String(params.key || "").trim();

    if (!verifyPasscode_(key)) {
      return jsonResponse_({ ok: false, error: "合言葉が一致しません" });
    }

    if (action === "ping") {
      const counts = getStatusCounts_();
      return jsonResponse_({
        ok: true,
        app: "sankei_dust_field_v1",
        pending: counts.pending,
        imported: counts.imported,
        hold: counts.hold,
        total: counts.total,
        server_time: formatNow_(),
      });
    }

    if (action === "list") {
      const statusFilter = String(params.status || "all").trim().toLowerCase();
      const items = listRecords_(statusFilter);
      const counts = getStatusCounts_();
      return jsonResponse_({
        ok: true,
        count: items.length,
        pending: counts.pending,
        total: counts.total,
        items: items,
      });
    }

    return jsonResponse_({ ok: false, error: "未対応のGETアクションです: " + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

/**
 * POST リクエスト処理
 * - { action: "submit", key, data }                : スマホPWAから現場データ受信（同一field_idは上書き）
 * - { action: "mark_imported", key, field_id(s) }  : 取込済に更新（PCアプリ連携用）
 * - { action: "mark_pending", key, field_id(s) }   : 未取込に戻す（PCアプリ連携用）
 * - { action: "delete", key, field_id(s) }         : 現場データ削除（PCアプリ連携用）
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return jsonResponse_({ ok: false, error: "他端末からの送信を処理中です。数秒後に再試行してください。" });
  }

  try {
    ensureSheetsExist_();
    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : "";
    if (!rawBody) {
      return jsonResponse_({ ok: false, error: "送信データが空です" });
    }

    let payload;
    try {
      payload = JSON.parse(rawBody);
    } catch (_parseErr) {
      return jsonResponse_({ ok: false, error: "JSON形式が不正です" });
    }

    const action = String(payload.action || "").trim();
    const key = String(payload.key || "").trim();

    if (!verifyPasscode_(key)) {
      return jsonResponse_({ ok: false, error: "合言葉が一致しません" });
    }

    if (action === "submit") {
      if (!payload.data || typeof payload.data !== "object") {
        return jsonResponse_({ ok: false, error: "現場データ(data)が含まれていません" });
      }
      const res = upsertFieldData_(payload.data);
      return jsonResponse_({
        ok: true,
        field_id: res.field_id,
        submitted_at: res.submitted_at,
        mode: res.mode,
        row: res.row,
      });
    }

    if (action === "mark_imported" || action === "mark_pending") {
      const ids = normalizeFieldIdList_(payload);
      if (ids.length === 0) {
        return jsonResponse_({ ok: false, error: "対象の field_id が指定されていません" });
      }
      const nextStatus = action === "mark_imported" ? STATUS_IMPORTED : STATUS_PENDING;
      const updated = updateStatusByFieldIds_(ids, nextStatus);
      return jsonResponse_({ ok: true, status: nextStatus, updated: updated });
    }

    if (action === "delete") {
      const ids = normalizeFieldIdList_(payload);
      if (ids.length === 0) {
        return jsonResponse_({ ok: false, error: "削除対象の field_id が指定されていません" });
      }
      const deleted = deleteByFieldIds_(ids);
      return jsonResponse_({ ok: true, deleted: deleted });
    }

    if (action === "archive_imported") {
      const archived = archiveImportedRowsCore_();
      return jsonResponse_({ ok: true, archived: archived });
    }

    return jsonResponse_({ ok: false, error: "未対応のPOSTアクションです: " + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * カスタムメニュー用コマンド
 * ========================================================================== */

/**
 * 1. シート初期構築・見出し作成（UI確認メッセージ付き）
 */
function setupSheetsInteractive() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const curName = String(ss.getName() || "").trim();
  if (!curName || curName === "無題のスプレッドシート" || curName === "Untitled spreadsheet") {
    ss.rename("粉じん測定データ");
  }
  ensureSheetsExist_(true);
  SpreadsheetApp.getUi().alert(
    "シート初期構築が完了しました",
    "スプレッドシート「" + ss.getName() + "」に以下の4シートを構築しました。\n\n" +
      "・" + SHEET_LIST + "（受信データ一覧・未取込ハイライト付）\n" +
      "・" + SHEET_POINTS + "（A/B測定点の1点1行明細）\n" +
      "・" + SHEET_ARCHIVE + "（取込済データの長期保管・復元対応）\n" +
      "・" + SHEET_CONFIG + "（合言葉・デプロイURL・自動集計）\n\n" +
      "次はApps Script画面から「ウェブアプリ」としてデプロイし、発行されたURLを「設定」シートのB3セルに貼り付けてください。",
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * 2. スマホ設定用URL（#gas=...&key=...）を発行してコピー用ダイアログ表示
 */
function showMobileSetupUrlDialog() {
  ensureSheetsExist_();
  const ui = SpreadsheetApp.getUi();
  const cfg = getConfigValues_();

  if (!cfg.gasUrl) {
    ui.alert(
      "GAS ウェブアプリURLが未入力です",
      "先に「設定」シートの B3 セルへ、デプロイ後に発行されたウェブアプリURL（https://script.google.com/macros/s/.../exec）を貼り付けてください。",
      ui.ButtonSet.OK
    );
    return;
  }
  if (!cfg.passcode) {
    ui.alert(
      "合言葉が未入力です",
      "「設定」シートの B2 セルに合言葉を入力してください。",
      ui.ButtonSet.OK
    );
    return;
  }

  const baseUrl = cfg.mobileUrl || DEFAULT_MOBILE_URL;
  const setupUrl =
    baseUrl +
    "#gas=" + encodeURIComponent(cfg.gasUrl) +
    "&key=" + encodeURIComponent(cfg.passcode);

  const html = HtmlService.createHtmlOutput(
    '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
      'body{font-family:sans-serif;font-size:13px;color:#162026;margin:14px;line-height:1.5;}' +
      'h3{margin:0 0 8px;font-size:15px;color:#7c4a1e;}' +
      'textarea{width:100%;box-sizing:border-box;font-family:monospace;font-size:12px;padding:8px;border:1px solid #c3ced3;border-radius:6px;background:#f8f9f8;}' +
      '.row{display:flex;gap:8px;justify-content:flex-end;margin-top:10px;}' +
      'button{padding:8px 14px;border-radius:6px;font-weight:700;cursor:pointer;border:1px solid #c3ced3;background:#fff;}' +
      '.pri{background:#7c4a1e;border-color:#7c4a1e;color:#fff;}' +
      '.msg{font-size:12px;color:#0d6e4b;font-weight:700;margin-right:auto;align-self:center;}' +
    '</style></head><body>' +
      '<h3>スマホ設定用URL（1タップ自動登録）</h3>' +
      '<p style="margin:0 0 8px;">このURLをLINEやメールで現場スマホへ送り、ブラウザで開くと「☁️設定」が自動で完了します。</p>' +
      '<textarea id="u" rows="4" readonly>' + escapeHtml_(setupUrl) + '</textarea>' +
      '<div class="row">' +
        '<span class="msg" id="m"></span>' +
        '<button class="pri" onclick="cp()">URLをコピー</button>' +
        '<button onclick="google.script.host.close()">閉じる</button>' +
      '</div>' +
      '<script>' +
        'function cp(){var el=document.getElementById("u");el.select();document.execCommand("copy");document.getElementById("m").textContent="コピーしました！";}' +
      '</script>' +
    '</body></html>'
  ).setWidth(520).setHeight(245);

  ui.showModalDialog(html, "スマホ設定用URLの発行");
}

/**
 * 選択中の行を「取込済」に一括更新
 */
function markSelectedRowsImported() {
  updateSelectedRowsStatus_(STATUS_IMPORTED);
}

/**
 * 選択中の行を「未取込」に一括戻し
 */
function markSelectedRowsPending() {
  updateSelectedRowsStatus_(STATUS_PENDING);
}

/**
 * 選択中の行の [DUST_FIELD_V1] 貼付用テキストを表示
 */
function showSelectedRowShareText() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();

  if (sheet.getName() !== SHEET_LIST) {
    ui.alert("「" + SHEET_LIST + "」シートで対象行を選択してから実行してください。");
    return;
  }

  const row = sheet.getActiveRange().getRow();
  if (row < 2) {
    ui.alert("データ行（2行目以降）を選択してください。");
    return;
  }

  const rawJson = String(sheet.getRange(row, COL_RAW_JSON).getValue() || "").trim();
  if (!rawJson) {
    ui.alert("選択行に「生JSON」データが入っていません。");
    return;
  }

  let obj;
  try {
    obj = JSON.parse(rawJson);
  } catch (_err) {
    ui.alert("選択行の生JSONを解析できませんでした。");
    return;
  }

  const b = obj.basic || {};
  const label = [b.customer_name, b.site_name, b.workplace_name].filter(Boolean).join(" / ") || "-";
  const text =
    "【粉じん現場データ】\n" +
    "測定日: " + (b.measurement_date || "-") + "\n" +
    "顧客/現場: " + label + "\n" +
    "入力者: " + (obj.entered_by || "-") + "\n" +
    "[DUST_FIELD_V1]" + JSON.stringify(obj) + "[/DUST_FIELD_V1]";

  const html = HtmlService.createHtmlOutput(
    '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
      'body{font-family:sans-serif;font-size:13px;color:#162026;margin:14px;line-height:1.5;}' +
      'h3{margin:0 0 8px;font-size:15px;color:#7c4a1e;}' +
      'textarea{width:100%;box-sizing:border-box;font-family:monospace;font-size:11.5px;padding:8px;border:1px solid #c3ced3;border-radius:6px;background:#f8f9f8;}' +
      '.row{display:flex;gap:8px;justify-content:flex-end;margin-top:10px;}' +
      'button{padding:8px 14px;border-radius:6px;font-weight:700;cursor:pointer;border:1px solid #c3ced3;background:#fff;}' +
      '.pri{background:#7c4a1e;border-color:#7c4a1e;color:#fff;}' +
      '.msg{font-size:12px;color:#0d6e4b;font-weight:700;margin-right:auto;align-self:center;}' +
    '</style></head><body>' +
      '<h3>PC報告書アプリ貼付用テキスト（' + escapeHtml_(label) + '）</h3>' +
      '<p style="margin:0 0 8px;">PC側アプリの「📋 テキスト貼付」へそのまま貼り付けて取り込めます。</p>' +
      '<textarea id="t" rows="9" readonly>' + escapeHtml_(text) + '</textarea>' +
      '<div class="row">' +
        '<span class="msg" id="m"></span>' +
        '<button class="pri" onclick="cp()">テキストをコピー</button>' +
        '<button onclick="google.script.host.close()">閉じる</button>' +
      '</div>' +
      '<script>' +
        'function cp(){var el=document.getElementById("t");el.select();document.execCommand("copy");document.getElementById("m").textContent="コピーしました！";}' +
      '</script>' +
    '</body></html>'
  ).setWidth(560).setHeight(340);

  ui.showModalDialog(html, "貼付用テキスト（[DUST_FIELD_V1]）");
}

/**
 * 現場データ一覧の生JSONから測定点明細シートを全件再生成
 */
function rebuildPointDetailsFromList() {
  ensureSheetsExist_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listSheet = ss.getSheetByName(SHEET_LIST);
  const pointSheet = ss.getSheetByName(SHEET_POINTS);

  const lastRow = listSheet.getLastRow();
  const allPointRows = [];

  if (lastRow >= 2) {
    const values = listSheet.getRange(2, 1, lastRow - 1, LIST_HEADERS.length).getValues();
    for (let i = 0; i < values.length; i++) {
      const submittedAt = String(values[i][COL_SUBMITTED_AT - 1] || "");
      const rawJson = String(values[i][COL_RAW_JSON - 1] || "").trim();
      if (!rawJson) continue;
      try {
        const obj = JSON.parse(rawJson);
        const rows = buildPointRows_(obj, submittedAt);
        for (let r = 0; r < rows.length; r++) allPointRows.push(rows[r]);
      } catch (_err) {
        // 不正JSON行はスキップ
      }
    }
  }

  const ptLastRow = pointSheet.getLastRow();
  if (ptLastRow >= 2) {
    pointSheet.getRange(2, 1, ptLastRow - 1, POINT_HEADERS.length).clearContent();
  }
  if (allPointRows.length > 0) {
    pointSheet.getRange(2, 1, allPointRows.length, POINT_HEADERS.length).setValues(allPointRows);
  }

  SpreadsheetApp.getUi().alert(
    "測定点明細を再生成しました",
    "現場データ一覧から " + allPointRows.length + " 点の測定データを展開しました。",
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * 動作確認用のサンプル現場データを1件投入
 */
function insertSampleTestData() {
  ensureSheetsExist_();
  const today = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd");
  const stamp = formatNow_();
  const sample = {
    format: "sankei_dust_field_v1",
    version: 1,
    field_id: "fld-sample-" + Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMddHHmmss"),
    created_at: stamp,
    updated_at: stamp,
    entered_by: "山田　太郎",
    measurer_names: ["山田　太郎"],
    basic: {
      customer_name: "株式会社サンプル工業",
      site_name: "第一工場",
      workplace_name: "粉砕・投入作業場",
      receipt_no: "C-2600001",
      measurement_date: today,
      indoor_outdoor: "屋内",
    },
    k_method: "parallel",
    input_mode: "counts",
    has_b_measurement: true,
    parallel: {
      total_counts: 35481,
      time_minutes: 60,
      flow_rate: 9.6,
      suction_volume: 0.576,
    },
    a_points: [
      { counts: 620, minutes: 5, cpm: 124, mass: null },
      { counts: 745, minutes: 5, cpm: 149, mass: null },
      { counts: 510, minutes: 5, cpm: 102, mass: null },
      { counts: 830, minutes: 5, cpm: 166, mass: null },
      { counts: 690, minutes: 5, cpm: 138, mass: null },
      { counts: 580, minutes: 5, cpm: 116, mass: null },
    ],
    b_points: [
      { counts: 2450, minutes: 10, cpm: 245, mass: null },
      { counts: 1890, minutes: 10, cpm: 189, mass: null },
      { counts: null, minutes: 10, cpm: null, mass: null },
    ],
    environment: {
      weather: "晴",
      temperature: 18.5,
      humidity: 48,
      airflow_min: "0.05",
      airflow_max: "0.18",
      area1_w: 8.5,
      area1_d: 6.0,
      area2_w: null,
      area2_d: null,
      a_day1_start: "09:30",
      a_day1_end: "10:15",
      a_day1_minutes: 45,
      b_start: "10:20",
      b_end: "10:45",
      b_minutes: 25,
    },
    meters: {
      parallel_meter_model: "LD3K2",
      parallel_cal_date: "令和8年7月",
      parallel_cal_no: "S000001",
      ab_meter_model: "LD3K2",
      ab_cal_date: "令和8年7月",
      ab_cal_no: "S000002",
    },
    notes: {
      process_and_source: "投入コンベアおよび破砕機周辺で発じんを確認。",
      exhaust_status: "局所排気装置は正常に稼働していた。",
      airflow_and_openings: "北側シャッター半開、南側窓閉鎖。",
      surrounding_impact: "特になし。",
      point_notes: "B1は破砕機投入口横、作業者呼吸域で測定。",
    },
  };

  const res = upsertFieldData_(sample);
  SpreadsheetApp.getUi().alert(
    "テストデータを投入しました",
    "現場データ一覧の " + res.row + " 行目と測定点明細シートへ登録しました。\n確認後は不要であれば行を削除してください。",
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * 「取込済」の現場をすべてアーカイブシートへ移動
 */
function archiveImportedRows() {
  ensureSheetsExist_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const listSheet = ss.getSheetByName(SHEET_LIST);
  const lastRow = listSheet ? listSheet.getLastRow() : 0;

  const targetRows = [];
  if (lastRow >= 2) {
    const vals = listSheet.getRange(2, 1, lastRow - 1, COL_FIELD_ID).getValues();
    for (let i = 0; i < vals.length; i++) {
      const status = String(vals[i][COL_STATUS - 1] || "").trim();
      const fid = String(vals[i][COL_FIELD_ID - 1] || "").trim();
      if (status === STATUS_IMPORTED && fid) {
        targetRows.push(i + 2);
      }
    }
  }

  if (targetRows.length === 0) {
    ui.alert("アーカイブ対象がありません", "状態が「" + STATUS_IMPORTED + "」の現場データが見つかりませんでした。", ui.ButtonSet.OK);
    return;
  }

  const ans = ui.alert(
    "取込済データをアーカイブしますか？",
    "「" + STATUS_IMPORTED + "」の " + targetRows.length + " 件を「" + SHEET_ARCHIVE + "」シートへ移動します。\n" +
      "（※ データは消えず、あとから一覧へ復元することもできます）",
    ui.ButtonSet.YES_NO
  );
  if (ans !== ui.Button.YES) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    ui.alert("他の処理を待機中です。数秒後にもう一度実行してください。");
    return;
  }
  try {
    const moved = archiveRowsFromList_(targetRows);
    ss.toast(moved + "件を「" + SHEET_ARCHIVE + "」シートへ移動しました。", "粉じん現場データ", 5);
  } finally {
    lock.releaseLock();
  }
}

/**
 * 現場データ一覧で選択中の行をアーカイブシートへ移動
 */
function archiveSelectedRows() {
  ensureSheetsExist_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();

  if (sheet.getName() !== SHEET_LIST) {
    ui.alert("「" + SHEET_LIST + "」シートで対象行を選択してから実行してください。");
    return;
  }

  const rows = getSelectedDataRows_(sheet);
  if (rows.length === 0) {
    ui.alert("2行目以降のデータ行を選択してください。");
    return;
  }

  let pendingCount = 0;
  const validRows = [];
  rows.forEach(function (r) {
    const fid = String(sheet.getRange(r, COL_FIELD_ID).getValue() || "").trim();
    if (!fid) return;
    const status = String(sheet.getRange(r, COL_STATUS).getValue() || "").trim();
    if (status === STATUS_PENDING) pendingCount++;
    validRows.push(r);
  });

  if (validRows.length === 0) {
    ui.alert("選択範囲に有効な現場データがありません。");
    return;
  }

  const warnText = pendingCount > 0
    ? "\n※ 選択中に「" + STATUS_PENDING + "」のデータが " + pendingCount + " 件含まれています。"
    : "";
  const ans = ui.alert(
    "選択行をアーカイブへ移動しますか？",
    "選択した " + validRows.length + " 件を「" + SHEET_ARCHIVE + "」シートへ移動します。" + warnText,
    ui.ButtonSet.YES_NO
  );
  if (ans !== ui.Button.YES) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    ui.alert("他の処理を待機中です。数秒後にもう一度実行してください。");
    return;
  }
  try {
    const moved = archiveRowsFromList_(validRows);
    ss.toast(moved + "件を「" + SHEET_ARCHIVE + "」シートへ移動しました。", "粉じん現場データ", 5);
  } finally {
    lock.releaseLock();
  }
}

/**
 * アーカイブシートで選択中の行を現場データ一覧へ戻す（測定点明細も自動復元）
 */
function restoreSelectedArchiveRows() {
  ensureSheetsExist_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();

  if (sheet.getName() !== SHEET_ARCHIVE) {
    ui.alert("「" + SHEET_ARCHIVE + "」シートで復元したい行を選択してから実行してください。");
    return;
  }

  const rows = getSelectedDataRows_(sheet);
  if (rows.length === 0) {
    ui.alert("2行目以降のデータ行を選択してください。");
    return;
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    ui.alert("他の処理を待機中です。数秒後にもう一度実行してください。");
    return;
  }

  try {
    const listSheet = ss.getSheetByName(SHEET_LIST);
    const existingIds = {};
    const listLastRow = listSheet.getLastRow();
    if (listLastRow >= 2) {
      const idVals = listSheet.getRange(2, COL_FIELD_ID, listLastRow - 1, 1).getValues();
      for (let i = 0; i < idVals.length; i++) {
        const fid = String(idVals[i][0] || "").trim();
        if (fid) existingIds[fid] = i + 2;
      }
    }

    const validRows = [];
    rows.forEach(function (r) {
      const vals = sheet.getRange(r, 1, 1, LIST_HEADERS.length).getValues()[0];
      const fid = String(vals[COL_FIELD_ID - 1] || "").trim();
      if (!fid) return;
      validRows.push({ rowNum: r, values: vals, fieldId: fid });
    });

    if (validRows.length === 0) {
      ui.alert("選択範囲に復元できるデータがありません。");
      return;
    }

    // 一覧シートへ復元＆測定点明細を再同期
    validRows.forEach(function (item) {
      const targetRow = existingIds[item.fieldId];
      if (targetRow >= 2) {
        listSheet.getRange(targetRow, 1, 1, LIST_HEADERS.length).setValues([item.values]);
      } else {
        const nextRow = Math.max(listSheet.getLastRow() + 1, 2);
        listSheet.getRange(nextRow, 1, 1, LIST_HEADERS.length).setValues([item.values]);
        existingIds[item.fieldId] = nextRow;
      }

      const rawJson = String(item.values[COL_RAW_JSON - 1] || "").trim();
      const submittedAt = String(item.values[COL_SUBMITTED_AT - 1] || "");
      if (rawJson) {
        try {
          const obj = JSON.parse(rawJson);
          syncPointDetailsForFieldId_(obj, submittedAt);
        } catch (_err) {
          // 生JSONがない場合は明細同期スキップ
        }
      }
    });

    // アーカイブシートから下から削除
    validRows
      .map(function (x) { return x.rowNum; })
      .sort(function (a, b) { return b - a; })
      .forEach(function (rowNum) {
        sheet.deleteRow(rowNum);
      });

    ss.toast(validRows.length + "件を「" + SHEET_LIST + "」へ復元しました。", "粉じん現場データ", 5);
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * 内部処理（シート構築・データ変換・CRUD）
 * ========================================================================== */

function ensureSheetsExist_(forceFormat) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. 現場データ一覧シート
  let listSheet = ss.getSheetByName(SHEET_LIST);
  let createdList = false;
  if (!listSheet) {
    listSheet = ss.insertSheet(SHEET_LIST);
    createdList = true;
  }
  if (createdList || forceFormat || listSheet.getLastRow() === 0) {
    setupListSheet_(listSheet);
  }

  // 2. 測定点明細シート
  let pointSheet = ss.getSheetByName(SHEET_POINTS);
  let createdPoint = false;
  if (!pointSheet) {
    pointSheet = ss.insertSheet(SHEET_POINTS);
    createdPoint = true;
  }
  if (createdPoint || forceFormat || pointSheet.getLastRow() === 0) {
    setupPointSheet_(pointSheet);
  }

  // 3. アーカイブシート
  let archiveSheet = ss.getSheetByName(SHEET_ARCHIVE);
  let createdArchive = false;
  if (!archiveSheet) {
    archiveSheet = ss.insertSheet(SHEET_ARCHIVE);
    createdArchive = true;
  }
  if (createdArchive || forceFormat || archiveSheet.getLastRow() === 0) {
    setupArchiveSheet_(archiveSheet);
  }

  // 4. 設定シート
  let configSheet = ss.getSheetByName(SHEET_CONFIG);
  let createdConfig = false;
  if (!configSheet) {
    configSheet = ss.insertSheet(SHEET_CONFIG);
    createdConfig = true;
  }
  if (createdConfig || forceFormat || configSheet.getLastRow() === 0) {
    setupConfigSheet_(configSheet);
  }
}

function setupListSheet_(sheet) {
  const headerRange = sheet.getRange(1, 1, 1, LIST_HEADERS.length);
  headerRange.setValues([LIST_HEADERS]);
  headerRange
    .setBackground("#7c4a1e")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setWrap(true);
  sheet.setRowHeight(1, 34);
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(4);

  // テキスト書式を適用する列（先頭ゼロ・日付変換・JSON破損防止）
  const maxRows = Math.max(sheet.getMaxRows(), 500);
  const textCols = [2, 3, 4, 5, 6, 30, 31, 32, 33, 35, 36, COL_RAW_JSON];
  textCols.forEach(function (col) {
    sheet.getRange(2, col, maxRows - 1, 1).setNumberFormat("@");
  });

  // 状態列プルダウン
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList([STATUS_PENDING, STATUS_IMPORTED, STATUS_HOLD], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, COL_STATUS, maxRows - 1, 1).setDataValidation(statusRule);

  // 条件付き書式（未取込行を淡いアンバー、取込済を淡いグリーンで視認性向上）
  const dataRange = sheet.getRange(2, 1, maxRows - 1, LIST_HEADERS.length);
  const rulePending = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$A2="' + STATUS_PENDING + '"')
    .setBackground("#fef9ee")
    .setRanges([dataRange])
    .build();
  const ruleImported = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$A2="' + STATUS_IMPORTED + '"')
    .setBackground("#f1f9f5")
    .setRanges([dataRange])
    .build();
  sheet.setConditionalFormatRules([rulePending, ruleImported]);

  // フィルタ作成（既存がなければ）
  if (!sheet.getFilter()) {
    sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 2), LIST_HEADERS.length).createFilter();
  }

  // 主要列の幅調整
  const widths = {
    1: 82, 2: 138, 3: 138, 4: 175, 5: 105, 6: 110, 7: 170, 8: 135, 9: 150,
    10: 78, 11: 120, 12: 165, 13: 165, 23: 240, 26: 190, 40: 200, 41: 180,
    42: 180, 43: 160, 44: 180, 45: 140
  };
  Object.keys(widths).forEach(function (colIdx) {
    sheet.setColumnWidth(Number(colIdx), widths[colIdx]);
  });
}

function setupPointSheet_(sheet) {
  const headerRange = sheet.getRange(1, 1, 1, POINT_HEADERS.length);
  headerRange.setValues([POINT_HEADERS]);
  headerRange
    .setBackground("#5e3614")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(1, 30);
  sheet.setFrozenRows(1);

  const maxRows = Math.max(sheet.getMaxRows(), 1000);
  [1, 2, 3, 8].forEach(function (col) {
    sheet.getRange(2, col, maxRows - 1, 1).setNumberFormat("@");
  });

  if (!sheet.getFilter()) {
    sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 2), POINT_HEADERS.length).createFilter();
  }

  sheet.setColumnWidth(1, 175);
  sheet.setColumnWidth(2, 138);
  sheet.setColumnWidth(3, 105);
  sheet.setColumnWidth(4, 165);
  sheet.setColumnWidth(5, 145);
}

function setupArchiveSheet_(sheet) {
  const headerRange = sheet.getRange(1, 1, 1, ARCHIVE_HEADERS.length);
  headerRange.setValues([ARCHIVE_HEADERS]);
  headerRange
    .setBackground("#4e5d67")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setWrap(true);
  sheet.setRowHeight(1, 34);
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(4);

  const maxRows = Math.max(sheet.getMaxRows(), 500);
  const textCols = [2, 3, 4, 5, 6, 30, 31, 32, 33, 35, 36, COL_RAW_JSON, ARCHIVE_HEADERS.length];
  textCols.forEach(function (col) {
    sheet.getRange(2, col, maxRows - 1, 1).setNumberFormat("@");
  });

  if (!sheet.getFilter()) {
    sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 2), ARCHIVE_HEADERS.length).createFilter();
  }

  const widths = {
    1: 82, 2: 138, 3: 138, 4: 175, 5: 105, 6: 110, 7: 170, 8: 135, 9: 150,
    45: 140, 46: 138
  };
  Object.keys(widths).forEach(function (colIdx) {
    sheet.setColumnWidth(Number(colIdx), widths[colIdx]);
  });
}

function setupConfigSheet_(sheet) {
  // 既存の入力値があれば保持
  const curPass = String(sheet.getRange("B2").getValue() || "").trim() || DEFAULT_PASSCODE;
  const curGasUrl = String(sheet.getRange("B3").getValue() || "").trim();
  const curMobileUrl = String(sheet.getRange("B4").getValue() || "").trim() || DEFAULT_MOBILE_URL;

  const rows = [
    ["項目", "設定値 / 自動集計", "説明"],
    ["合言葉（パスコード）", curPass, "スマホPWA「☁️設定」の合言葉と一致させてください（再デプロイ不要で変更可）"],
    ["GAS ウェブアプリURL", curGasUrl, "デプロイ後に発行された https://script.google.com/macros/s/.../exec を貼付"],
    ["スマホPWA ベースURL", curMobileUrl, "スマホ現場入力アプリの公開URL"],
    [
      "スマホ設定用URL（自動生成）",
      '=IF(AND(B3<>"",B2<>""),B4&"#gas="&ENCODEURL(B3)&"&key="&ENCODEURL(B2),"B2（合言葉）とB3（GAS URL）を入力してください")',
      "このURLをスマホで開くと1タップでクラウド連携設定が完了します"
    ],
    ["集計サマリー", "", "現場データ一覧・測定点明細・アーカイブから自動集計されます"],
    ["総受信件数（一覧）", "=COUNTA('" + SHEET_LIST + "'!D2:D)", "現場データ一覧にある稼働中の件数"],
    ["未取込件数", '=COUNTIF(\'' + SHEET_LIST + '\'!A2:A,"' + STATUS_PENDING + '")', "PC報告書アプリへまだ取り込んでいない件数"],
    ["取込済件数", '=COUNTIF(\'' + SHEET_LIST + '\'!A2:A,"' + STATUS_IMPORTED + '")', "PC報告書アプリへ取り込み完了した件数"],
    ["保留件数", '=COUNTIF(\'' + SHEET_LIST + '\'!A2:A,"' + STATUS_HOLD + '")', "保留ステータスの件数"],
    ["総測定点数（明細）", "=COUNTA('" + SHEET_POINTS + "'!A2:A)", "測定点明細シートに展開されたA・B測定点の総数"],
    ["アーカイブ件数", "=COUNTA('" + SHEET_ARCHIVE + "'!D2:D)", "アーカイブシートへ移動・保管済みの現場件数"],
  ];

  sheet.getRange(1, 1, rows.length, 3).setValues(rows);

  // 書式調整
  sheet.getRange("A1:C1")
    .setBackground("#7c4a1e")
    .setFontColor("#ffffff")
    .setFontWeight("bold");
  sheet.getRange("A6:C6")
    .setBackground("#f7efe6")
    .setFontColor("#7c4a1e")
    .setFontWeight("bold");
  sheet.getRange("A2:A5").setFontWeight("bold").setBackground("#f8f9f8");
  sheet.getRange("A7:A12").setFontWeight("bold").setBackground("#f8f9f8");
  sheet.getRange("B2:B4").setNumberFormat("@").setBackground("#fffef7");
  sheet.getRange("B5").setWrap(true);
  sheet.getRange("B7:B12").setHorizontalAlignment("right").setFontWeight("bold");

  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(2, 420);
  sheet.setColumnWidth(3, 420);
  sheet.setRowHeight(1, 30);
  sheet.setRowHeight(5, 42);
}

function getSelectedDataRows_(sheet) {
  const rangeList = sheet.getActiveRangeList();
  const ranges = rangeList ? rangeList.getRanges() : [sheet.getActiveRange()];
  const rowSet = {};
  ranges.forEach(function (r) {
    if (!r) return;
    const start = Math.max(r.getRow(), 2);
    const end = r.getLastRow();
    for (let row = start; row <= end; row++) {
      rowSet[row] = true;
    }
  });
  return Object.keys(rowSet).map(Number).sort(function (a, b) { return a - b; });
}

function archiveImportedRowsCore_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listSheet = ss.getSheetByName(SHEET_LIST);
  const lastRow = listSheet ? listSheet.getLastRow() : 0;
  if (lastRow < 2) return 0;

  const targetRows = [];
  const vals = listSheet.getRange(2, 1, lastRow - 1, COL_FIELD_ID).getValues();
  for (let i = 0; i < vals.length; i++) {
    const status = String(vals[i][COL_STATUS - 1] || "").trim();
    const fid = String(vals[i][COL_FIELD_ID - 1] || "").trim();
    if (status === STATUS_IMPORTED && fid) {
      targetRows.push(i + 2);
    }
  }
  return archiveRowsFromList_(targetRows);
}

function archiveRowsFromList_(rowNumbers) {
  if (!rowNumbers || rowNumbers.length === 0) return 0;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listSheet = ss.getSheetByName(SHEET_LIST);
  const archiveSheet = ss.getSheetByName(SHEET_ARCHIVE);
  const pointSheet = ss.getSheetByName(SHEET_POINTS);
  const archivedAt = formatNow_();

  const sortedAsc = rowNumbers.slice().sort(function (a, b) { return a - b; });
  const archiveRows = [];
  const archivedFieldIds = [];
  const rowsToDelete = [];

  sortedAsc.forEach(function (rowNum) {
    if (rowNum < 2 || rowNum > listSheet.getLastRow()) return;
    const vals = listSheet.getRange(rowNum, 1, 1, LIST_HEADERS.length).getValues()[0];
    const fid = String(vals[COL_FIELD_ID - 1] || "").trim();
    if (!fid) return;
    archiveRows.push(vals.concat([archivedAt]));
    archivedFieldIds.push(fid);
    rowsToDelete.push(rowNum);
  });

  if (archiveRows.length === 0) return 0;

  const startRow = Math.max(archiveSheet.getLastRow() + 1, 2);
  archiveSheet.getRange(startRow, 1, archiveRows.length, ARCHIVE_HEADERS.length).setValues(archiveRows);

  // 一覧シートから下から削除して行番号ズレを防止
  rowsToDelete.sort(function (a, b) { return b - a; }).forEach(function (rowNum) {
    listSheet.deleteRow(rowNum);
  });

  // 測定点明細シートからも該当現場IDを削除（復元時は生JSONから自動再生成）
  if (pointSheet) {
    deletePointRowsByFieldIds_(pointSheet, archivedFieldIds);
  }

  return archiveRows.length;
}

function getConfigValues_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = ss.getSheetByName(SHEET_CONFIG);
  if (!cfgSheet) {
    return {
      passcode: DEFAULT_PASSCODE,
      gasUrl: "",
      mobileUrl: DEFAULT_MOBILE_URL,
    };
  }
  const passcode = String(cfgSheet.getRange("B2").getValue() || "").trim() || DEFAULT_PASSCODE;
  const gasUrl = String(cfgSheet.getRange("B3").getValue() || "").trim();
  const mobileUrl = String(cfgSheet.getRange("B4").getValue() || "").trim() || DEFAULT_MOBILE_URL;
  return { passcode: passcode, gasUrl: gasUrl, mobileUrl: mobileUrl };
}

function verifyPasscode_(inputKey) {
  const expected = getConfigValues_().passcode;
  return Boolean(expected) && String(inputKey || "").trim() === expected;
}

function getStatusCounts_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_LIST);
  const lastRow = sheet ? sheet.getLastRow() : 0;
  if (lastRow < 2) {
    return { pending: 0, imported: 0, hold: 0, total: 0 };
  }
  const values = sheet.getRange(2, 1, lastRow - 1, COL_FIELD_ID).getValues();
  let pending = 0;
  let imported = 0;
  let hold = 0;
  let total = 0;
  for (let i = 0; i < values.length; i++) {
    const status = String(values[i][COL_STATUS - 1] || "").trim();
    const fid = String(values[i][COL_FIELD_ID - 1] || "").trim();
    if (!fid && !status) continue;
    total++;
    if (status === STATUS_IMPORTED) imported++;
    else if (status === STATUS_HOLD) hold++;
    else pending++;
  }
  return { pending: pending, imported: imported, hold: hold, total: total };
}

function listRecords_(statusFilter) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_LIST);
  const lastRow = sheet ? sheet.getLastRow() : 0;
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, LIST_HEADERS.length).getValues();
  const items = [];
  for (let i = 0; i < values.length; i++) {
    const rowVals = values[i];
    const status = String(rowVals[COL_STATUS - 1] || "").trim();
    const fieldId = String(rowVals[COL_FIELD_ID - 1] || "").trim();
    if (!fieldId) continue;

    if (statusFilter === "pending" || statusFilter === STATUS_PENDING) {
      if (status !== STATUS_PENDING) continue;
    } else if (statusFilter === "imported" || statusFilter === STATUS_IMPORTED) {
      if (status !== STATUS_IMPORTED) continue;
    }

    const rawJson = String(rowVals[COL_RAW_JSON - 1] || "").trim();
    let parsed = null;
    if (rawJson) {
      try {
        parsed = JSON.parse(rawJson);
      } catch (_err) {
        parsed = null;
      }
    }

    items.push({
      row: i + 2,
      status: status || STATUS_PENDING,
      submitted_at: String(rowVals[COL_SUBMITTED_AT - 1] || ""),
      imported_at: String(rowVals[COL_IMPORTED_AT - 1] || ""),
      field_id: fieldId,
      data: parsed,
    });
  }
  return items;
}

/**
 * 現場データを一覧シートへUpsert（同一field_idは上書き更新）し、測定点明細も同期
 */
function upsertFieldData_(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listSheet = ss.getSheetByName(SHEET_LIST);
  const submittedAt = formatNow_();

  const fieldId = String(data.field_id || "").trim() ||
    ("fld-" + Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMddHHmmss") + "-" + Math.random().toString(36).slice(2, 6));
  data.field_id = fieldId;

  const rowValues = buildListRow_(data, submittedAt);

  // 既存 field_id の検索
  let targetRow = -1;
  const lastRow = listSheet.getLastRow();
  if (lastRow >= 2) {
    const idCol = listSheet.getRange(2, COL_FIELD_ID, lastRow - 1, 1).getValues();
    for (let i = 0; i < idCol.length; i++) {
      if (String(idCol[i][0] || "").trim() === fieldId) {
        targetRow = i + 2;
        break;
      }
    }
  }

  let mode;
  if (targetRow >= 2) {
    listSheet.getRange(targetRow, 1, 1, LIST_HEADERS.length).setValues([rowValues]);
    mode = "updated";
  } else {
    targetRow = Math.max(lastRow + 1, 2);
    listSheet.getRange(targetRow, 1, 1, LIST_HEADERS.length).setValues([rowValues]);
    mode = "inserted";
  }

  // 測定点明細シートを同期
  syncPointDetailsForFieldId_(data, submittedAt);

  return {
    field_id: fieldId,
    submitted_at: submittedAt,
    mode: mode,
    row: targetRow,
  };
}

function buildListRow_(obj, submittedAt) {
  const b = obj.basic || {};
  const m = obj.meters || {};
  const p = obj.parallel || {};
  const env = obj.environment || {};
  const notes = obj.notes || {};
  const isOutdoor = b.indoor_outdoor === "屋外";

  const measurers = Array.isArray(obj.measurer_names) && obj.measurer_names.length > 0
    ? obj.measurer_names.join("、")
    : String(obj.entered_by || "");

  const parMeter = [m.parallel_meter_model, m.parallel_cal_no, m.parallel_cal_date].filter(Boolean).join(" / ");
  const abMeter = [m.ab_meter_model, m.ab_cal_no, m.ab_cal_date].filter(Boolean).join(" / ");

  const isParallel = obj.k_method === "parallel";
  const pCnt = numOrBlank_(p.total_counts);
  const pMin = numOrBlank_(p.time_minutes);
  const pFlow = numOrBlank_(p.flow_rate);
  const pVol = numOrBlank_(p.suction_volume);
  const parCpm = (isParallel && pCnt !== "" && pMin !== "" && pMin > 0) ? Math.floor(pCnt / pMin) : "";

  // A測定集計
  const aPts = isOutdoor ? [] : (Array.isArray(obj.a_points) ? obj.a_points : []);
  const aSummary = summarizePoints_(aPts, "A");

  // B測定集計
  const hasB = isOutdoor ? true : Boolean(obj.has_b_measurement);
  const bPts = hasB && Array.isArray(obj.b_points) ? obj.b_points : [];
  const bSummary = summarizePoints_(bPts, "B");

  // 面積計算
  const a1w = numOrBlank_(env.area1_w);
  const a1d = numOrBlank_(env.area1_d);
  const a2w = numOrBlank_(env.area2_w);
  const a2d = numOrBlank_(env.area2_d);
  const areaParts = [];
  let areaSum = 0;
  let hasArea = false;
  if (a1w !== "" && a1d !== "") {
    areaSum += a1w * a1d;
    areaParts.push(a1w + "×" + a1d);
    hasArea = true;
  }
  if (a2w !== "" && a2d !== "") {
    areaSum += a2w * a2d;
    areaParts.push(a2w + "×" + a2d);
    hasArea = true;
  }
  const areaTotal = hasArea ? Math.round(areaSum * 10) / 10 : "";

  return [
    STATUS_PENDING,                                // 1: 状態
    submittedAt,                                   // 2: 送信日時
    "",                                            // 3: 取込日時
    String(obj.field_id || ""),                    // 4: 現場ID
    String(b.measurement_date || ""),              // 5: 測定日
    String(b.receipt_no || ""),                    // 6: 受付番号
    String(b.customer_name || ""),                 // 7: 顧客名
    String(b.site_name || ""),                     // 8: 現場・工場名
    String(b.workplace_name || ""),                // 9: 単位作業場所名
    String(b.indoor_outdoor || "屋内"),            // 10: 屋内・屋外
    measurers,                                     // 11: 測定者
    parMeter,                                      // 12: 併行用粉じん計
    abMeter,                                       // 13: A・B用粉じん計
    isParallel ? "併行測定" : "過去データ等",       // 14: K値方式
    isParallel ? pCnt : "",                        // 15: 併行カウント
    isParallel ? pMin : "",                        // 16: 併行時間(分)
    isParallel ? pFlow : "",                       // 17: 吸引流量(L/min)
    isParallel ? pVol : "",                        // 18: 吸引空気量(㎥)
    parCpm,                                        // 19: 併行相対濃度(cpm)
    aSummary.count > 0 ? aSummary.count : "",      // 20: A測定点数
    aSummary.avgCpm,                               // 21: A平均cpm
    aSummary.maxCpm,                               // 22: A最大cpm
    aSummary.detailText,                           // 23: A測定内訳
    hasB ? "実施" : "未実施",                      // 24: B測定実施
    bSummary.maxCpm,                               // 25: B最大cpm
    bSummary.detailText,                           // 26: B測定内訳
    String(env.weather || ""),                     // 27: 天気
    numOrBlank_(env.temperature),                  // 28: 温度(℃)
    numOrBlank_(env.humidity),                     // 29: 相対湿度(%)
    String(env.airflow_min || ""),                 // 30: 気流最小(m/s)
    String(env.airflow_max || ""),                 // 31: 気流最大(m/s)
    isOutdoor ? "" : String(env.a_day1_start || ""), // 32: A開始
    isOutdoor ? "" : String(env.a_day1_end || ""),   // 33: A終了
    isOutdoor ? "" : numOrBlank_(env.a_day1_minutes), // 34: A所要(分)
    String(env.b_start || ""),                     // 35: B開始
    String(env.b_end || ""),                       // 36: B終了
    numOrBlank_(env.b_minutes),                    // 37: B所要(分)
    areaTotal,                                     // 38: 面積合計(㎡)
    areaParts.join(" / "),                         // 39: 面積内訳
    String(notes.process_and_source || ""),        // 40: 作業工程・発じん源
    String(notes.exhaust_status || ""),            // 41: 局排・全体換気
    String(notes.airflow_and_openings || ""),      // 42: 気流・開口部
    String(notes.surrounding_impact || ""),        // 43: 周囲の影響
    String(notes.point_notes || ""),               // 44: 測定点特記事項
    JSON.stringify(obj),                           // 45: 生JSON
  ];
}

function summarizePoints_(pts, prefix) {
  const cpms = [];
  const parts = [];
  let filledCount = 0;

  for (let i = 0; i < pts.length; i++) {
    const pt = pts[i] || {};
    const cnt = numOrBlank_(pt.counts);
    const min = numOrBlank_(pt.minutes);
    let cpm = numOrBlank_(pt.cpm);
    if (cpm === "" && cnt !== "" && min !== "" && min > 0) {
      cpm = Math.floor(cnt / min);
    }
    const mass = numOrBlank_(pt.mass);
    if (cnt === "" && cpm === "" && mass === "") continue;

    filledCount++;
    const tag = prefix + (i + 1);
    if (cpm !== "") {
      cpms.push(cpm);
      parts.push(cnt !== "" && min !== "" ? tag + ":" + cpm + "cpm(" + cnt + "/" + min + "分)" : tag + ":" + cpm + "cpm");
    } else if (mass !== "") {
      parts.push(tag + ":" + mass + "mg/㎥");
    } else if (cnt !== "") {
      parts.push(tag + ":" + cnt + "cnt");
    }
  }

  let avgCpm = "";
  let maxCpm = "";
  if (cpms.length > 0) {
    let sum = 0;
    let maxVal = cpms[0];
    for (let j = 0; j < cpms.length; j++) {
      sum += cpms[j];
      if (cpms[j] > maxVal) maxVal = cpms[j];
    }
    avgCpm = Math.round((sum / cpms.length) * 10) / 10;
    maxCpm = maxVal;
  }

  return {
    count: filledCount,
    avgCpm: avgCpm,
    maxCpm: maxCpm,
    detailText: parts.join(", "),
  };
}

function buildPointRows_(obj, submittedAt) {
  const rows = [];
  const b = obj.basic || {};
  const fieldId = String(obj.field_id || "");
  const isOutdoor = b.indoor_outdoor === "屋外";

  const pushPoints = function (pts, kindLabel, prefix) {
    if (!Array.isArray(pts)) return;
    for (let i = 0; i < pts.length; i++) {
      const pt = pts[i] || {};
      const cnt = numOrBlank_(pt.counts);
      const min = numOrBlank_(pt.minutes);
      let cpm = numOrBlank_(pt.cpm);
      if (cpm === "" && cnt !== "" && min !== "" && min > 0) {
        cpm = Math.floor(cnt / min);
      }
      const mass = numOrBlank_(pt.mass);
      if (cnt === "" && cpm === "" && mass === "") continue;

      rows.push([
        fieldId,
        submittedAt,
        String(b.measurement_date || ""),
        String(b.customer_name || ""),
        String(b.workplace_name || ""),
        String(b.indoor_outdoor || "屋内"),
        kindLabel,
        prefix + (i + 1),
        cnt,
        min,
        cpm,
        mass,
      ]);
    }
  };

  if (!isOutdoor) {
    pushPoints(obj.a_points, "A測定", "A");
  }
  if (isOutdoor || obj.has_b_measurement) {
    pushPoints(obj.b_points, "B測定", "B");
  }

  return rows;
}

function syncPointDetailsForFieldId_(obj, submittedAt) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const pointSheet = ss.getSheetByName(SHEET_POINTS);
  if (!pointSheet) return;

  const fieldId = String(obj.field_id || "").trim();
  deletePointRowsByFieldIds_(pointSheet, [fieldId]);

  const newRows = buildPointRows_(obj, submittedAt);
  if (newRows.length > 0) {
    const startRow = Math.max(pointSheet.getLastRow() + 1, 2);
    pointSheet.getRange(startRow, 1, newRows.length, POINT_HEADERS.length).setValues(newRows);
  }
}

function deletePointRowsByFieldIds_(pointSheet, fieldIds) {
  const idSet = {};
  fieldIds.forEach(function (id) { idSet[String(id || "").trim()] = true; });
  const lastRow = pointSheet.getLastRow();
  if (lastRow < 2) return;

  const ids = pointSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  // 下から削除して行番号ズレを防ぐ
  for (let i = ids.length - 1; i >= 0; i--) {
    const val = String(ids[i][0] || "").trim();
    if (idSet[val]) {
      pointSheet.deleteRow(i + 2);
    }
  }
}

function updateStatusByFieldIds_(fieldIds, nextStatus) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_LIST);
  const lastRow = sheet ? sheet.getLastRow() : 0;
  if (lastRow < 2) return 0;

  const idSet = {};
  fieldIds.forEach(function (id) { idSet[String(id || "").trim()] = true; });

  const idCol = sheet.getRange(2, COL_FIELD_ID, lastRow - 1, 1).getValues();
  const stamp = nextStatus === STATUS_IMPORTED ? formatNow_() : "";
  let updated = 0;

  for (let i = 0; i < idCol.length; i++) {
    const fid = String(idCol[i][0] || "").trim();
    if (idSet[fid]) {
      const rowNum = i + 2;
      sheet.getRange(rowNum, COL_STATUS).setValue(nextStatus);
      sheet.getRange(rowNum, COL_IMPORTED_AT).setValue(stamp);
      updated++;
    }
  }
  return updated;
}

function deleteByFieldIds_(fieldIds) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listSheet = ss.getSheetByName(SHEET_LIST);
  const pointSheet = ss.getSheetByName(SHEET_POINTS);
  const idSet = {};
  fieldIds.forEach(function (id) { idSet[String(id || "").trim()] = true; });

  let deleted = 0;
  if (listSheet && listSheet.getLastRow() >= 2) {
    const ids = listSheet.getRange(2, COL_FIELD_ID, listSheet.getLastRow() - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {
      if (idSet[String(ids[i][0] || "").trim()]) {
        listSheet.deleteRow(i + 2);
        deleted++;
      }
    }
  }
  if (pointSheet) {
    deletePointRowsByFieldIds_(pointSheet, fieldIds);
  }
  return deleted;
}

function updateSelectedRowsStatus_(nextStatus) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();

  if (sheet.getName() !== SHEET_LIST) {
    ui.alert("「" + SHEET_LIST + "」シートで対象行を選択してから実行してください。");
    return;
  }

  const rangeList = sheet.getActiveRangeList();
  const ranges = rangeList ? rangeList.getRanges() : [sheet.getActiveRange()];
  const rowSet = {};

  ranges.forEach(function (r) {
    if (!r) return;
    const start = Math.max(r.getRow(), 2);
    const end = r.getLastRow();
    for (let row = start; row <= end; row++) {
      rowSet[row] = true;
    }
  });

  const rows = Object.keys(rowSet).map(Number);
  if (rows.length === 0) {
    ui.alert("2行目以降のデータ行を選択してください。");
    return;
  }

  const stamp = nextStatus === STATUS_IMPORTED ? formatNow_() : "";
  let count = 0;
  rows.forEach(function (row) {
    const fid = String(sheet.getRange(row, COL_FIELD_ID).getValue() || "").trim();
    if (!fid) return;
    sheet.getRange(row, COL_STATUS).setValue(nextStatus);
    sheet.getRange(row, COL_IMPORTED_AT).setValue(stamp);
    count++;
  });

  ss.toast(count + "件を「" + nextStatus + "」に更新しました。", "粉じん現場データ", 4);
}

/* ============================================================================
 * ユーティリティ
 * ========================================================================== */

function normalizeFieldIdList_(payload) {
  const out = [];
  if (payload.field_id) out.push(String(payload.field_id).trim());
  if (Array.isArray(payload.field_ids)) {
    payload.field_ids.forEach(function (x) {
      const s = String(x || "").trim();
      if (s && out.indexOf(s) < 0) out.push(s);
    });
  }
  return out.filter(Boolean);
}

function numOrBlank_(v) {
  if (v === "" || v === null || v === undefined) return "";
  const n = Number(v);
  return isFinite(n) ? n : "";
}

function formatNow_() {
  return Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm");
}

function escapeHtml_(s) {
  return String(s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
