# 配信と依存更新

[DESIGN.md](../../DESIGN.md) の詳細。NuGet への公開と、依存更新を取り込むまでの検証の流れを示す。

## NuGet への公開

`main` のコミットに付けた軽量タグ `vX.Y.Z` の push で、`.github/workflows/publish.yml` が Windows 上で動く。手動実行は同じタグでのやり直しに使い、タグ以外の ref は拒否する。

1. タグが実行対象のコミットを指す軽量タグであること、そのコミットが既定ブランチの祖先であること、`Directory.Build.props` の版がタグと一致することを確かめる。
2. 復元、Release ビルド、テスト、パッケージ作成を行う。
3. 作成したパッケージの ID、版、`net11.0-windows` 用の `AlphaFS.dll` を照合する。
4. NuGet.org の Trusted Publishing で短期資格情報を取得し、公開する。

NuGet の版番号は再利用できない。そのため、照合に失敗した場合は認証と公開へ進ませない。

## 依存更新

1. Dependabot が毎週、GitHub Actions と NuGet の更新を確認する。minor と patch は1つの PR に集約し、major は個別の PR にする。
2. `dependency-validation.yml` が PR をビルドし、テストする。
3. `dependabot-auto-merge.yml` が既定ブランチ側の定義で動き、Dependabot の署名付きコミットであること、差分が依存更新だけであること、検証とほかの check が成功していることを確かめてマージする。major も同じ条件で対象になる。
4. `GITHUB_TOKEN` によるマージでは push 起点の CI が動かないため、マージ後に既定ブランチの検証を明示的に起動する。

判定のジョブは読み取り権限だけを持ち、書き込み権限はマージのジョブに限る。PR のコードは自動マージの workflow では実行しない。

## 設計判断

| 判断 | 理由 | 代償 |
| --- | --- | --- |
| 公開 workflow は Git、.NET のインストールスクリプト、PowerShell での OIDC 交換だけで構成する | Node ベースの Action に依存せず、短期資格情報で公開できる | SDK の導入に、外部の配布元への接続が必要になる |
| minor・patch を集約し、major を分ける | 日常の PR を減らしつつ、破壊的変更を個別に検証できる | 集約した更新の1つが失敗すると、同じ PR のほかの更新も保留になる |
| 検証に成功した依存更新を自動でマージする | 手作業なしで依存を新しく保てる | テストが検知できない不具合は `main` に入り得る |
