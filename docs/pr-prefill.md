# 請購單預填契約

外部的本機工具（例如用 `file://` 開啟的「安德斯虛擬辦公室」）可以打開線上請購單

`https://kalvin7775-spec.github.io/bom-system/form-pr.html`

並把欄位帶好。沒有 `autoSubmit` 時，人檢查後自己按既有的「送出存檔」。`autoSubmit: true` 且這個瀏覽器**已經登入、有編輯權限**時，才自動走同一支送出（`postPr`，`noAuto: true`）。頁面不會代為登入、不會改單號規則。請購單號仍在送出時由系統取號。

實作只在 `form-pr.html`。Word 範本沒有改。手動送出的確認視窗也還在；只有自動送出會略過確認框。

## 怎麼開

網址片段（資料留在瀏覽器，不會送到伺服器）：

```text
https://kalvin7775-spec.github.io/bom-system/form-pr.html#prefill=<base64url>
```

`<base64url>` 是 **UTF-8 JSON** 的 base64url（`+` → `-`、`/` → `_`、補位 `=` 可省略）。片段必須剛好是 `#prefill=` 開頭，後面只有這一段編碼。查詢字串（例如 `?v=...`）可以留著，頁面清掉片段時會保留它。

讀取後頁面立刻用 `history.replaceState` 拿掉片段，網址列不再留著預填內容。編碼不合法也會清掉，並顯示錯誤橫幅，**不會**填表、**不會**送出。

也可在開啟視窗的 `load` 之後，由 **opener** 再送一次同一份 JSON（片段已足夠；兩者都送時，後到的 `postMessage` 覆蓋片段）：

```js
opened.postMessage({type:'anders-pr-prefill', data: payload}, '*');
```

`data` 是 JSON 物件本身，不是 base64。頁面只接受 `event.source === window.opener` 的訊息。`file://` 的來源是 `"null"`，所以**不**核對 origin。不要加 `noopener` / `noreferrer`，否則沒有 opener，這則訊息會被丟掉；請改用網址片段。請在子視窗的 `load` 之後再送，頁面還沒開始聽的訊息會遺失。送兩次同一份資料是安全的。

## JSON

```json
{
  "v": 1,
  "kind": "一般採購",
  "requester": "方信堯",
  "req": "方信堯",
  "dept": "製造部",
  "tax": "5%",
  "currency": "台幣",
  "date": "2026-11-26",
  "vendor": "尚鈦光電",
  "memo": "",
  "items": [
    {
      "code": "",
      "name": "ZZ-E138-ROLLPAPER/捲筒紙...",
      "qty": 1,
      "unit": "CTN",
      "price": 1600,
      "proj": ""
    }
  ],
  "source": "SQC261125007A.pdf"
}
```

- `v` 必須是數字 `1`。不是就整份拒絕。
- 不認識的鍵（含 `no`、`amt`，以及單頭的 `amount`）忽略。`ref` 已支援，見欄位對照。明細的 `items[].amount` 才會用，見下面。
- 鍵省略：該欄維持頁面原值（新表單的預設是請購單別「一般採購」、幣別「台幣」、請購日期今天、簽核預設人名）。
- 鍵在、值是 `""` 或 `null`：該欄清成空白。
- `items` 省略：明細不動。`items: []`：11 列全部清空。有 `items` 時先清空 11 列再依序填，第 1 列是 `items[0]`。
- 超過 11 列只留前 11 列，橫幅會註明其餘略過。
- 數量、單價空白就留空。每一列金額沿用原本的兩位小數規則（整數不補 `.00`）：
  - 數量與單價都有值：金額＝數量 × 單價。若同時給了 `amount`，而且和數量 × 單價相差超過 0.005，仍用數量 × 單價，並 `console.warn`。相差在 0.005 以內就靜默沿用數量 × 單價。
  - 數量或單價有一邊空白，而且給了 `amount`：這一列用 `amount`（例如手續費，沒有數量、單位、單價）。
  - `amount` 省略或空白：金額當 0。
- 數量合計只加有填數量的列（只有金額的列不加）。金額合計加每一列金額，含只有金額的列。

### 欄位對照

| JSON | 表單 `data-k` | 畫面上的欄 |
| --- | --- | --- |
| `kind` | `KIND` | 請購單別 |
| `requester` | `USER` | 請購人員 |
| `req` | `REQ` | 簽核列的請購人。省略時，若 `requester` 有文字就用同一人 |
| `autoSubmit` | （不進表單欄） | 只有布林值 `true` 才自動送出。省略、`false`、字串 `"true"` 都當手動 |
| `ref` | （不進表單欄） | 呼叫端回報識別碼，≦1200 字元（上限 200），僅英數與 `._:-`。不顯示、不存檔，只在 `anders-pr-submitted` 原樣回傳；格式不符則忽略並在橫幅註明 |
| `currency` | `CUR` | 請購幣別 |
| `dept` | `DEPT` | 請購部門 |
| `tax` | `TAX` | 營業稅率 |
| `date` | `DATE` | 請購日期 |
| `vendor` | `VENDOR` | 供應廠商 |
| `memo` | `MEMO` | 備註 |
| `items[].code` | `I{n}CODE` | 品號 |
| `items[].name` | `I{n}NAME` | 品名規格 |
| `items[].qty` | `I{n}QTY` | 請購數量 |
| `items[].unit` | `I{n}UNIT` | 單位 |
| `items[].price` | `I{n}PRICE` | 請購單價 |
| `items[].amount` | `I{n}AMT` | 請購金額。可省略。數量與單價都有值時由頁面用數量 × 單價；否則用這個金額 |
| `items[].proj` | `I{n}PROJ` | 專案代號 |
| `source` | （不進表單欄） | 橫幅上的來源檔名 |

`{n}` 從 1 到 11。請購單號 `NO` 不預填。登入後既有的 `fillNo()` 仍依請購日期顯示預覽號，正式號碼仍是按送出時才取。`GM`／`BUYER`／`MGR` 維持頁面預設。

`req` 可省略。省略時若 `requester` 有文字，請購人設成同一人（範例是方信堯，虛擬辦公室裡的代理人「金剛」），**不要**改成登入者姓名。`req` 有寫就用 `req`，蓋過 `requester`。兩個都沒寫時，請購人仍是空白，登入後才依原規則帶入登入者姓名。

### 日期

接受 `YYYY-MM-DD`、`YYYY/MM/DD`、`YYYY.MM.DD`。寫進欄位時一律變成表單原本的 `YYYY.MM.DD`（月、日補兩位）。範例 `2026-11-26` 顯示為 `2026.11.26`。不是合法日期就留空，並在橫幅註明，送出前人要自己補。

### 請購人員、部門、廠商

這三欄現在是自由文字，不是下拉選單。預填直接寫入文字。

若該欄是 `<select class="in" data-k="...">`，或文字欄有 `list` 指向 `<datalist>`：

- 與選項的 value 或文字相同（先看完全一致，再忽略空白與大小寫）就選取該項。
- `<select>` 對不到：選到空白，橫幅寫「不在選項中，已留空」。
- `<datalist>` 對不到：仍照原文填入，橫幅寫「不在清單中，已照原文填入」。

### 橫幅

成功時一定有這句：

```text
已由安德斯虛擬辦公室預填，請檢查後按送出
```

有 `source` 時接在後面：`來源：` 與檔名。欄位被截斷、對不到選項、日期無效、多出來的列，會加在下一行。橫幅用文字節點，不會把檔名或欄位值當成 HTML。

失敗時橫幅改為錯誤說明（紅底），**不會**出現上面那句成功句，也**不會**填表。

人按「新表單」或「載入範例」會清掉橫幅與這次預填。檢視已送出的單時，預填不會蓋掉那張單。

### 登入

沒登入時登入閘門仍蓋住全頁。預填會先寫進欄位（閘門後面），並把檢查過的內容放在這個分頁的 `sessionStorage`（鍵 `anders_pr_prefill_v1`，這是內部實作，請不要自己寫）。重新整理後片段已經不在了，頁面仍會從 `sessionStorage` 再填一次。登入成功（含共用密碼的唯讀登入）之後才刪掉這份暫存，避免人改過的內容在重整時被蓋掉。登入失敗就留著。

唯讀帳號看得到預填，但不能送出。`autoSubmit: true` 時橫幅會寫原因，並且通知 opener（見下），不會呼叫 `postPr`。

### 自動送出

`autoSubmit` 必須是布林值 `true`。

1. 這個瀏覽器還沒登入：欄位照填，暫存留著，橫幅改成 `登入後將自動送出`（加上來源檔名）。登入成功且有編輯或管理員權限之後才送出。共用密碼是唯讀，不會送出。
2. 已經登入且 `canWrite()`：預填套上、既有驗證通過之後，呼叫和「送出存檔」同一支 `submitPr`：`apiPost('postPr', null, {rec, summary, noAuto:true})`。確認框略過。單號仍由系統回傳的 `d.no` 為準。
3. 驗證沒過（沒日期、日期格式不對、還沒讀到雲端單號、沒有品項、某一列沒有品號也沒有品名）：不送出，橫幅寫和手動送出相同的原因，並通知 opener。暫存留著，重整不會偷偷送出。
4. 每次預填只自動送一次。呼叫 `postPr` 之前先把 `anders_pr_prefill_v1` 清掉，並把這份內容的指紋寫進 `anders_pr_prefill_done`。指紋含表頭欄位、`ref`，以及每一列的品號、品名、數量、單位、單價、專案代號與金額。`ref` 不同就視為另一份。重整或同一分頁再打開同一份內容，不會再自動送，橫幅改回「請檢查後按送出」（不再寫「登入後將自動送出」）。人仍可按「送出存檔」再送一張。
5. 送出成功後橫幅為 `已自動送出，請購單號 ` 加上系統給的單號。接著呼叫既有的 Word 匯出（會下載），再呼叫既有的列印／PDF（`window.print()`，瀏覽器可能跳出列印對話框）。
6. 結果用 `postMessage` 回給 `window.opener`（沒有 opener 就略過）：

```js
{type:'anders-pr-submitted', no:'PR-2611001', ok:true, error:'', ref:'<呼叫端給的 ref>'}
```

失敗時 `ok: false`、`no` 為空字串、`error` 是原因，有 `ref` 時一併帶回。還沒登入、尚未嘗試送出時不發這則訊息。沒有 `ref`（或格式不符被略過）時，訊息不含 `ref` 這個鍵。

人在預填頁按「送出存檔」而且成功時，若這個分頁有來自辦公室的預填，也會送出同一則訊息（帶著當初的 `ref`）。沒有 opener 就略過。

### 大小與不信任的輸入

| 項目 | 上限 |
| --- | --- |
| 片段字元 | 100,000 |
| 解出的 JSON 字元 | 50,000 |
| `kind` / `requester` / `req` / `dept` | 40 字 |
| `currency` / `tax` / `unit` | 20 字 |
| `vendor` | 80 字 |
| `code` / `proj` | 80 字 |
| `memo` / `name` | 500 字 |
| `source` | 120 字 |
| `ref` | 200 字 |
| `items` | 11 列 |
| `qty` / `price` / `amount` | 有限數、≥ 0、≤ 1e9，最多四位小數 |

文字只接受字串（`null` 視同空白）。控制字元與換行會去掉，超長截斷並在橫幅註明。數量與單價接受 JSON 數字或十進位字串（可含千分位逗號）；負數、非數字留空並註明。四捨五入到小數四位時會註明。

整份結構不對（不是物件、`v` 不是 1、`items` 不是陣列、編碼或 JSON 壞了、太大）就整份不填。

## 範例

```js
function b64url(obj){
  const bytes = new TextEncoder().encode(JSON.stringify(obj));
  let bin = '';
  bytes.forEach(b => { bin += String.fromCharCode(b); });
  return btoa(bin).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, '');
}

const payload = {
  v: 1,
  kind: '一般採購',
  requester: '方信堯',
  req: '方信堯',          // 可省略；省略時請購人＝requester
  // autoSubmit: true,   // 只有這個瀏覽器已登入且有編輯權限才會自動送出
  dept: '製造部',
  tax: '5%',
  currency: '台幣',
  date: '2026-11-26',
  vendor: '尚鈦光電',
  memo: '',
  items: [{
    code: '',
    name: 'ZZ-E138-ROLLPAPER/捲筒紙...',
    qty: 1,
    unit: 'CTN',
    price: 1600,
    proj: ''
  }],
  source: 'SQC261125007A.pdf'
};

const url = 'https://kalvin7775-spec.github.io/bom-system/form-pr.html#prefill=' + b64url(payload);
const opened = window.open(url); // 不要 noopener
opened.addEventListener('load', () => {
  opened.postMessage({type: 'anders-pr-prefill', data: payload}, '*');
});
window.addEventListener('message', (ev) => {
  if (!ev.data || ev.data.type !== 'anders-pr-submitted') return;
  // ev.data.no、ev.data.ok、ev.data.error；有 ref 時還有 ev.data.ref
});
```

上面這份範例（沒有 `autoSubmit`）編碼後，請購日期欄是 `2026.11.26`，請購人員與請購人都是方信堯，第 1 列金額與合計是 `1600`，單位合計是 `CTN`。請購單號在按送出之前仍是空的（登入後才會出現既有的預覽號）。沒寫 `req` 時，請購人一樣是方信堯。這列沒有 `amount`，送出時的品項也不會多這個鍵，和舊單一樣。

只有金額的列（數量、單價留空）要帶 `amount`。例如品項 119 再加上手續費 30：

```json
"items": [
  {"code": "ME0900019", "name": "IR 940nm LED燈板", "qty": 10, "unit": "PCS", "price": 11.9, "proj": "F-00006"},
  {"name": "for net order amount under US$500", "amount": 30}
]
```

第 1 列金額是 `119`（10 × 11.9；這列就算寫了不一樣的 `amount` 也會被數量 × 單價蓋掉）。第 2 列金額是 `30`。數量合計是 `10`，金額合計是 `149`。

同一份編碼（含 `req`，可直接貼到網址後面）：

```text
#prefill=eyJ2IjoxLCJraW5kIjoi5LiA6Iis5o6h6LO8IiwicmVxdWVzdGVyIjoi5pa55L-h5aCvIiwicmVxIjoi5pa55L-h5aCvIiwiZGVwdCI6IuijvemAoOmDqCIsInRheCI6IjUlIiwiY3VycmVuY3kiOiLlj7DluaMiLCJkYXRlIjoiMjAyNi0xMS0yNiIsInZlbmRvciI6IuWwmumIpuWFiembuyIsIm1lbW8iOiIiLCJpdGVtcyI6W3siY29kZSI6IiIsIm5hbWUiOiJaWi1FMTM4LVJPTExQQVBFUi_mjbLnrZLntJkuLi4iLCJxdHkiOjEsInVuaXQiOiJDVE4iLCJwcmljZSI6MTYwMCwicHJvaiI6IiJ9XSwic291cmNlIjoiU1FDMjYxMTI1MDA3QS5wZGYifQ
```

同一份再加上 `"autoSubmit": true`（已登入且有編輯權限才會自己送出）：

```text
#prefill=eyJ2IjoxLCJraW5kIjoi5LiA6Iis5o6h6LO8IiwicmVxdWVzdGVyIjoi5pa55L-h5aCvIiwicmVxIjoi5pa55L-h5aCvIiwiZGVwdCI6IuijvemAoOmDqCIsInRheCI6IjUlIiwiY3VycmVuY3kiOiLlj7DluaMiLCJkYXRlIjoiMjAyNi0xMS0yNiIsInZlbmRvciI6IuWwmumIpuWFiembuyIsIm1lbW8iOiIiLCJpdGVtcyI6W3siY29kZSI6IiIsIm5hbWUiOiJaWi1FMTM4LVJPTExQQVBFUi_mjbLnrZLntJkuLi4iLCJxdHkiOjEsInVuaXQiOiJDVE4iLCJwcmljZSI6MTYwMCwicHJvaiI6IiJ9XSwic291cmNlIjoiU1FDMjYxMTI1MDA3QS5wZGYiLCJhdXRvU3VibWl0Ijp0cnVlfQ
```
