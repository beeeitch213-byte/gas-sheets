# ip-report(家の外向けIPアドレスの記録)

外出先からスマホの Wake-on-LAN アプリ(Mocha WOL)で家の PC を起こすために、家の外向けIPv4アドレスを
学習ノート(Google スプレッドシート「クロエ・エミのプロンプト学習ノート」)の「IP記録」タブに自動で記録する。

- `IP記録.js` — 単体の Apps Script プロジェクト(学習ノートに紐付けない)。ウェブアプリの `doPost` で受け取って書く。
  自動デプロイ(`clasp-push.yml`)の対象外なので、直したらマスターがエディタに貼り直して、デプロイを「新しいバージョン」で更新する(URL は変わらない)。
- `chloe_ip_report.ps1` — PC(`E:\Ai\Chloe\tools`)に置く。外向けIPv4を調べて POST する。UTF-8(BOM付き)で保存する(Windows PowerShell 5.1 が日本語を読めるように)。

## しくみ

- PC が「ログオン時と毎日 8:00・18:00」(イラスト作成の時刻にそろえた。2026/12/12 マスターの指示)に `{ token, ip }` を POST する。IPv4 専用の確認サイト(api.ipify.org → ipv4.icanhazip.com → v4.ident.me の順)から取り、IPv4 の形のものだけ使う。
- 合言葉(スクリプトプロパティ `IP_REPORT_TOKEN`、英数字64文字)が合わないリクエストは何も書かない。
- 「IP記録」タブ: 列は 日時/IPv4アドレス/前回から変わったか/最終確認日時。新しいものが2行目(上)。
  IP が前回(2行目)と同じなら行を増やさず「最終確認日時」だけ更新する。変わったときだけ1行足す。200行を超えた古い行は消す。
- IP アドレスと合言葉は、Apps Script の実行ログにも PC のログ(`chloe_ip_report.log`)にも書かない(`setupIpReport` が合言葉を1回出すのを除く)。
- PC 側の送り先URLと合言葉は `chloe_ip_report.config.json`(PC のみ。リポジトリに入れない)。

## 設置の手順(マスターが行う)

1. https://script.google.com で「新しいプロジェクト」を作り、名前を「IP記録」にして、`IP記録.js` の中身を貼って保存する。
2. 関数 `setupIpReport` を実行する(初回は Google の許可画面が出る)。学習ノートに「IP記録」タブができ、実行ログに合言葉が出る。
3. 「デプロイ → 新しいデプロイ → 種類: ウェブアプリ」、次のユーザーとして実行: 自分、アクセスできるユーザー: 全員 でデプロイし、ウェブアプリのURL(`.../exec`)を控える。
4. `chloe_ip_report.ps1` を `E:\Ai\Chloe\tools` に置き、PowerShell で次を実行して URL と合言葉を入れる(続けて1回送る)。
   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File E:\Ai\Chloe\tools\chloe_ip_report.ps1 -Setup
   ```
5. タスクスケジューラに登録する(下の「登録コマンド」)。

合言葉が漏れたかもしれないときは `resetIpReportToken` を実行し、4. をやり直す。

## 登録コマンド(タスクスケジューラ)

```powershell
$ps1 = 'E:\Ai\Chloe\tools\chloe_ip_report.ps1'
$action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$ps1`""
$atLogon = New-ScheduledTaskTrigger -AtLogOn -User "$env:USERDOMAIN\$env:USERNAME"
$atLogon.Delay = 'PT1M'
$morning = New-ScheduledTaskTrigger -Daily -At '08:00'
$evening = New-ScheduledTaskTrigger -Daily -At '18:00'
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 5)
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName 'Chloe_IP_Report' -Action $action -Trigger $atLogon, $morning, $evening -Settings $settings -Principal $principal -Description '家の外向けIPv4を学習ノートの「IP記録」に送る'
```

- 「アクセスが拒否されました」と出たら、PowerShell を管理者として開いて同じコマンドを実行する。
- 登録済みのタスクの時刻だけ変える: 上の `$atLogon`〜`$evening` の行を実行してから `Set-ScheduledTask -TaskName 'Chloe_IP_Report' -Trigger $atLogon, $morning, $evening`。
- 試しに今すぐ動かす: `Start-ScheduledTask -TaskName 'Chloe_IP_Report'`。結果は `chloe_ip_report.log`。
- やめる: `Unregister-ScheduledTask -TaskName 'Chloe_IP_Report'`。

## 注意

- 外向けIPv4が他の家と共有されている回線(IPv6 IPoE の DS-Lite / MAP-E など)だと、記録された IP でもポート転送が届かないことがある。WOL が届かないときはルーターの接続方式を確認する。
- 学習ノートを人と共有しているときは、「IP記録」タブも見える。気になるときはタブを非表示にするか保護する。
