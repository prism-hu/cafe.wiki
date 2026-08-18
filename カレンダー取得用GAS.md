（2026年8月18日時点）

サイエンスカフェの予約カレンダー（Google カレンダー）を読み書きしている GAS のコードです。
サイネージの表示判定 API（`doGet`）もこのプロジェクトに同居しています。

> **正本について:** コードの正本は事務局ローカルの `booking` リポジトリ（clasp で GAS に push）です。
> このページは共有用のスナップショット（2026-08-18 時点）。編集の際は事務局までご連絡ください。
> 二重管理を避けるため、GAS 本体をどこで管理するかは相談中です。
>
> **⚠️ 2026-08-18 に ken がサイネージ用の変更3点を GAS に直接デプロイ済み**（@7）。
> booking リポジトリへの取り込みが必要です。変更内容は
> [cafe#3 のコメント](https://github.com/prism-hu/cafe/issues/3)参照。本ページは取り込み前提で
> **変更後のコード**を載せています。
>
> **⚠️ デプロイ時の注意:** Web アプリは `executeAs: USER_DEPLOYING` のため、別のアカウントで
> `clasp deploy` すると実行ユーザーがその人に切り替わる。その人がスクリプトの OAuth 承認を
> していないと `/exec` が 403 になる（2026-08-18 に発生。現在の実行者は ken のアカウント）。

## 前提

- **カレンダー ID はコードに書かず、スクリプトプロパティ `CALENDAR_ID`** に入れています
  （GAS エディタ > プロジェクトの設定 > スクリプト プロパティ）。ほかに `SLACK_WEBHOOK_URL` / `OFFICE_EMAIL` / `TZ` があります
- カレンダーのイベントタイトルは **`【貸切】<所属>` / `【イベント】<所属>` / `【部分利用】<所属>`** の3種で運用しています（予約フォームの利用形態から自動生成）。氏名・連絡先はカレンダーに入れず、スプレッドシートが正です
- ランタイムは V8。`appsscript.json` には **`webapp` 設定（`executeAs: USER_DEPLOYING`, `access: ANYONE_ANONYMOUS`）が必須**です。これが無いまま `clasp deploy` すると、ウェブアプリの定義が消えて `/exec` が 404 になります（実際に起きました）

## カレンダーの読み書き（`services/calendar.js` 全文）

```javascript
// dateStr: 'YYYY-MM-DD'。その日の 00:00〜翌00:00 のイベントを ISO文字列区間で返す。
function listEventsOnDate_(dateStr, tz, calendarId) {
  const cal = calendarId ? CalendarApp.getCalendarById(calendarId) : CalendarApp.getDefaultCalendar();
  const dayStart = new Date(dateStr + 'T00:00:00');
  // getEvents は Invalid Date を渡されても例外を出さず空配列を返すため、
  // ここで止めないと「重複なし」と区別できない偽の安全判定になる
  if (isNaN(dayStart.getTime())) throw new Error('日付を解釈できません: ' + dateStr);
  const dayEnd = new Date(dayStart.getTime() + 24 * 60 * 60 * 1000);
  const events = cal.getEvents(dayStart, dayEnd);
  return events.map(function (e) {
    return {
      id: e.getId(),
      title: e.getTitle(),
      start: Utilities.formatDate(e.getStartTime(), tz, "yyyy-MM-dd'T'HH:mm"),
      end: Utilities.formatDate(e.getEndTime(), tz, "yyyy-MM-dd'T'HH:mm")
    };
  });
}

function createBookingEvent_(booking, title, calendarId, tz) {
  const cal = calendarId ? CalendarApp.getCalendarById(calendarId) : CalendarApp.getDefaultCalendar();
  if (!cal) throw new Error('カレンダーを取得できません（CALENDAR_ID・共有権限を確認）');
  const start = new Date(booking.start + ':00');
  const end = new Date(booking.end + ':00');
  // 解釈できない日時で 2000-01-01 等のゴミイベントを作らないための防波堤
  if (isNaN(start.getTime()) || isNaN(end.getTime())) {
    throw new Error('日時を解釈できません: start=' + booking.start + ' end=' + booking.end);
  }
  const ev = cal.createEvent(title, start, end); // 説明・場所に個人情報を入れない
  return ev.getId();
}

function deleteEvent_(eventId, calendarId) {
  const cal = calendarId ? CalendarApp.getCalendarById(calendarId) : CalendarApp.getDefaultCalendar();
  const ev = cal.getEventById(eventId);
  if (ev) ev.deleteEvent();
}

// 変更の自動承認・事務局承認で既存イベントを新内容に付け替える。
// イベントが見つからない場合は例外（呼び出し側がステータスを変えずに中断する）
function updateBookingEvent_(eventId, booking, title, calendarId) {
  const cal = calendarId ? CalendarApp.getCalendarById(calendarId) : CalendarApp.getDefaultCalendar();
  const ev = cal ? cal.getEventById(eventId) : null;
  if (!ev) throw new Error('変更対象のイベントが見つかりません: ' + eventId);
  const start = new Date(booking.start + ':00');
  const end = new Date(booking.end + ':00');
  if (isNaN(start.getTime()) || isNaN(end.getTime())) {
    throw new Error('日時を解釈できません: start=' + booking.start + ' end=' + booking.end);
  }
  ev.setTitle(title);
  ev.setTime(start, end);
}
```

## サイネージ判定 API（`Main.js` 抜粋）

サイネージ（`cafe.prism-hu.org/signage/`）が **2分ごとに匿名アクセスでポーリング**する `doGet` です。
`today` は種別3値に匿名化した互換用フィールド、`todayFull` はタイムライン型ヘッダー用に
label（種別プレフィックスを外したタイトル残り）を含みます。カレンダー自体が公開
（LP に embed）でタイトル全文が誰でも読めるため、label を返しても新たな露出にはなりません。

```javascript
// ===== サイネージ用 Web アプリ =====
var SIGNAGE_BUFFER_MIN = 15; // 貸切・イベント開始の何分前から掲示に切り替えるか

function signageState_(dateStr) {
  var cfg = getConfig_();
  var now = Utilities.formatDate(new Date(), cfg.tz, "yyyy-MM-dd'T'HH:mm");
  var today = dateStr || now.slice(0, 10);
  var events = listEventsOnDate_(today, cfg.tz, cfg.calendarId);
  var state = decideSignageMode(
    events, now, SIGNAGE_BUFFER_MIN, getForceSignageFlag_(), getOverrideUrl_()
  );
  // バナー用の当日予定。匿名化（kind 3値・時刻のみ）は pure 側で行い、
  // タイトル原文はここから先に出さない
  state.today = buildTodaySchedule(events, now);
  // タイムライン型ヘッダー用（終了済み込み・label 付き）。旧サイネージは today を
  // 見続けるので、切替期間中も互換が保たれる
  state.todayFull = buildTodayScheduleFull(events, today);
  return state;
}

// サイネージ（display.html）が2分毎にポーリングする。匿名アクセス可でデプロイするため、
// 返すのは表示モードと終了時刻のみ。障害時は通常表示に倒す（掲示が固まる事故を防ぐ）。
// 表示確認用に ?date=YYYY-MM-DD で対象日を切り替えられる（省略時は当日）
function doGet(e) {
  var out;
  try {
    var d = (e && e.parameter && /^\d{4}-\d{2}-\d{2}$/.test(e.parameter.date))
      ? e.parameter.date : null;
    out = signageState_(d);
  } catch (err) {
    console.error('doGet failed: ' + err);
    out = { mode: 'normal', until: null, overrideUrl: null };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}
```

### 応答の形

```json
{
  "mode": "normal",
  "until": null,
  "overrideUrl": null,
  "today": [
    { "start": "16:00", "end": "16:30", "kind": "private" }
  ],
  "todayFull": [
    { "start": "16:00", "end": "16:30", "kind": "private", "label": "PRISM-HU" }
  ]
}
```

- `mode`: `normal`（ポスター巡回）/ `private`（貸切掲示）/ `open`（イベント掲示）/ `override`（臨時URL）
- `until`: 掲示の終了時刻（`YYYY-MM-DDTHH:mm`）。normal では null
- `today`: 当日の占有予定（旧バナー互換用）。`kind` は `private` / `open` / `partial` の3値。**終了済みの予定はサーバー側で除外済み**
- `todayFull`: ヘッダー用。**終了済みも含む**。`label` はタイトルから種別プレフィックスを外した残り。日跨ぎ・終日イベントは当日境界（`00:00`〜`24:00`）に丸める
- 優先順位: 強制貸切フラグ > 臨時URL > 【貸切】 > 【イベント】 > 通常。区間は半開 `[start, end)`

## 判定の純粋ロジック（`pure/signage.js` 全文）

GAS API に依存しない純粋関数で、Jest でテストしています（判定・変換のルールはここが正）。

```javascript
// サイネージ表示モード判定（純粋ロジック・GAS API 非依存）
// events: [{ title, start, end }]（start/end は 'YYYY-MM-DDTHH:mm'、listEventsOnDate_ と同形）
// now: 'YYYY-MM-DDTHH:mm'
// bufferMin: 開始前バッファ（分）。開始 bufferMin 前から掲示に切り替える
// force: 強制貸切表示フラグ（true なら常に private）
// overrideUrl: 管理シートに貼られた臨時表示URL（省略可。無効値は無視する）
// 優先順位: force > 臨時URL > 貸切 > イベント > 通常。区間は半開 [start, end)

var SIGNAGE_PREFIX = { PRIVATE: '【貸切】', OPEN: '【イベント】' };

// 管理シートの臨時表示URL欄は事務員が手で入力するため、貼り間違い（説明文・http://・
// javascript: など）でサイネージが壊れないよう https:// のみを通す。
function sanitizeOverrideUrl(url) {
  if (typeof url !== 'string') return null;
  var s = url.trim();
  return s.indexOf('https://') === 0 ? s : null;
}

function addMinutes(dt, minutes) {
  var d = new Date(dt);
  d.setMinutes(d.getMinutes() + minutes);
  var p = function (n) { return (n < 10 ? '0' : '') + n; };
  return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) +
    'T' + p(d.getHours()) + ':' + p(d.getMinutes());
}

function decideSignageMode(events, now, bufferMin, force, overrideUrl) {
  if (force) return { mode: 'private', until: null, overrideUrl: null };
  var url = sanitizeOverrideUrl(overrideUrl);
  if (url) return { mode: 'override', until: null, overrideUrl: url };
  var activeWith = function (prefix) {
    return events.filter(function (e) {
      return String(e.title || '').indexOf(prefix) === 0 &&
        addMinutes(e.start, -bufferMin) <= now && now < e.end;
    });
  };
  var latestEnd = function (list) {
    return list.map(function (e) { return e.end; }).sort().pop();
  };
  var privates = activeWith(SIGNAGE_PREFIX.PRIVATE);
  if (privates.length) return { mode: 'private', until: latestEnd(privates), overrideUrl: null };
  var opens = activeWith(SIGNAGE_PREFIX.OPEN);
  if (opens.length) return { mode: 'open', until: latestEnd(opens), overrideUrl: null };
  return { mode: 'normal', until: null, overrideUrl: null };
}

// 当日の占有予定をバナー表示用に匿名化して返す。
// タイトルは kind 3値に落とし、原文・所属名はクライアントへ渡さない（API は公開のため）。
// 終了済み（now >= end。半開区間は decideSignageMode と同じ）はここで除く。
var TODAY_KIND_PREFIX = [
  { prefix: '【貸切】', kind: 'private' },
  { prefix: '【イベント】', kind: 'open' },
  { prefix: '【部分利用】', kind: 'partial' }
];

function buildTodaySchedule(events, now) {
  return events.map(function (e) {
    var title = String(e.title || '');
    var kind = null;
    for (var i = 0; i < TODAY_KIND_PREFIX.length; i++) {
      if (title.indexOf(TODAY_KIND_PREFIX[i].prefix) === 0) {
        kind = TODAY_KIND_PREFIX[i].kind;
        break;
      }
    }
    if (!kind) return null;
    if (now >= e.end) return null;
    return { start: String(e.start).slice(11), end: String(e.end).slice(11), kind: kind };
  }).filter(Boolean).sort(function (a, b) {
    return a.start < b.start ? -1 : (a.start > b.start ? 1 : 0);
  });
}

// タイムライン型ヘッダー用の当日予定。buildTodaySchedule と違い
// - 終了済みも含む（ヘッダーが薄表示でタイムラインに残すため）
// - label（タイトルから種別プレフィックスを外した残り）を含む
// dateStr（'YYYY-MM-DD'）の日の外にはみ出す部分（日跨ぎ・終日イベント）は 00:00〜24:00 に
// 丸める。HH:MM しか受け取らない表示側で end < start（幅が負・終日が終了済み扱い）に
// なるのを防ぐため
function buildTodayScheduleFull(events, dateStr) {
  return events.map(function (e) {
    var title = String(e.title || '');
    var kind = null, label = '';
    for (var i = 0; i < TODAY_KIND_PREFIX.length; i++) {
      if (title.indexOf(TODAY_KIND_PREFIX[i].prefix) === 0) {
        kind = TODAY_KIND_PREFIX[i].kind;
        label = title.slice(TODAY_KIND_PREFIX[i].prefix.length).trim();
        break;
      }
    }
    if (!kind) return null;
    var start = String(e.start) < dateStr + 'T00:00' ? '00:00' : String(e.start).slice(11);
    var end = String(e.end) > dateStr + 'T23:59' ? '24:00' : String(e.end).slice(11);
    return { start: start, end: end, kind: kind, label: label };
  }).filter(Boolean).sort(function (a, b) {
    return a.start < b.start ? -1 : (a.start > b.start ? 1 : 0);
  });
}

if (typeof module !== 'undefined') {
  module.exports = {
    decideSignageMode, addMinutes, sanitizeOverrideUrl,
    buildTodaySchedule, buildTodayScheduleFull
  };
}
```

## 動作確認

GAS エディタで `Main.js` → `devSignageCheck` を実行すると、現在時刻・強制フラグ・臨時URL・
カレンダーの予定・判定結果・バナー内容がまとめてログに出ます。
