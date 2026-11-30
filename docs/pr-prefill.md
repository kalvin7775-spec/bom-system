# 請購單預填契約

外部的本機工具（例如用 `file://` 開啟的「安德斯虛擬辦公室」）可以打開線上請購單

`https://kalvin7775-spec.github.io/bom-system/form-pr.html`

並把欄位帶好。人在頁面上檢查後，自己按既有的「送出存檔」。頁面**不會**自動送出、**不會**呼叫 `postPr`、**不會**跳過登入。請購單號仍照現在的規則，在送出時由系統取號。

實作只在 `form-pr.html`。Word 範本與送出／編號程式沒有改。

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
- 不認識的鍵（含 `no`、`amount`、`amt`）忽略。
- 鍵省略：該欄維持頁面原值（新表單的預設是請購單別「一般採購」、幣別「台幣」、請購日期今天、簽核預設人名）。
- 鍵在、值是 `""` 或 `null`：該欄清成空白。
- `items` 省略：明細不動。`items: []`：11 列全部清空。有 `items` 時先清空 11 列再依序填，第 1 列是 `items[0]`。
- 超過 11 列只留前 11 列，橫幅會註明其餘略過。
- 數量、單價空白就留空。頁面用既有的 `recalc()` 算每列金額與合計（數量 × 單價，沿用原本的兩位小數規則）。不要在 JSON 裡帶金額。

### 欄位對照

| JSON | 表單 `data-k` | 畫面上的欄 |
| --- | --- | --- |
| `kind` | `KIND` | 請購單別 |
| `requester` | `USER` | 請購人員 |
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
| （頁面計算） | `I{n}AMT` | 請購金額 |
| `items[].proj` | `I{n}PROJ` | 專案代號 |
| `source` | （不進表單欄） | 橫幅上的來源檔名 |

`{n}` 從 1 到 11。簽核欄 `GM`／`BUYER`／`MGR`／`REQ` 與請購單號 `NO` 不在這份契約裡，頁面維持原規則：單號不預填；登入後既有的 `fillNo()` 仍會依請購日期顯示預覽號，正式號碼仍是按送出時才取。`REQ`（簽核的請購人）若是空的，既有邏輯仍會帶入登入者姓名，與 `requester`（請購人員）不是同一個欄。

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

唯讀帳號看得到預填，但既有權限仍不能送出。

### 大小與不信任的輸入

| 項目 | 上限 |
| --- | --- |
| 片段字元 | 100,000 |
| 解出的 JSON 字元 | 50,000 |
| `kind` / `requester` / `dept` | 40 字 |
| `currency` / `tax` / `unit` | 20 字 |
| `vendor` | 80 字 |
| `code` / `proj` | 80 字 |
| `memo` / `name` | 500 字 |
| `source` | 120 字 |
| `items` | 11 列 |
| `qty` / `price` | 有限數、≥ 0、≤ 1e9，最多四位小數 |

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
```

上面這份範例編碼後，請購日期欄是 `2026.11.26`，第 1 列金額與合計是 `1600`，單位合計是 `CTN`，請購單號在按送出之前仍是空的（登入後才會出現既有的預覽號）。

同一份編碼（可直接貼到網址後面）：

```text
#prefill=eyJ2IjoxLCJraW5kIjoi5LiA6Iis5o6h6LO8IiwicmVxdWVzdGVyIjoi5pa55L-h5aCvIiwiZGVwdCI6IuijvemAoOmDqCIsInRheCI6IjUlIiwiY3VycmVuY3kiOiLlj7DluaMiLCJkYXRlIjoiMjAyNi0xMS0yNiIsInZlbmRvciI6IuWwmumIpuWFiembuyIsIm1lbW8iOiIiLCJpdGVtcyI6W3siY29kZSI6IiIsIm5hbWUiOiJaWi1FMTM4LVJPTExQQVBFUi_mjbLnrZLntJkuLi4iLCJxdHkiOjEsInVuaXQiOiJDVE4iLCJwcmljZSI6MTYwMCwicHJvaiI6IiJ9XSwic291cmNlIjoiU1FDMjYxMTI1MDA3QS5wZGYifQ
```
