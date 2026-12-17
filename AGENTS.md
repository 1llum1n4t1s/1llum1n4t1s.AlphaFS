# AGENTS.md

このリポジトリで作業するコーディングエージェント向けの指示。

## 概要

1llum1n4t1s.AlphaFS は、アーカイブ済みの [alphaleonis/AlphaFS](https://github.com/alphaleonis/AlphaFS) を引き継いで保守する .NET ライブラリのフォーク。拡張長パス、NTFS 代替データストリーム、ジャンクション・ハードリンク、TxF、SMB/DFS など、`System.IO` にない Win32 ファイルシステム機能を提供する。

- 対象は `net11.0-windows`。ライブラリは AnyCPU、テストホストは x64。
- ライブラリは NativeAOT 互換（`IsAotCompatible=true`）を保つ。
- NuGet パッケージは `1llum1n4t1s.AlphaFS`。版は `Directory.Build.props` の `<Version>` だけで管理し、csproj には書かない。

## ビルドとテスト

```bash
dotnet build AlphaFS.slnx

# 全テスト
dotnet test AlphaFS.slnx

# 名前で絞り込む
dotnet test tests/AlphaFS.UnitTest/AlphaFS.UnitTest.csproj --filter "FullyQualifiedName~TestMethodName"

# NuGet パッケージを artifacts/ に作る
dotnet pack src/AlphaFS/AlphaFS.csproj -c Release -o artifacts
```

`icon/app.ico` を作り直すときは `pwsh -NoProfile -File icon/generate_icon.ps1` を実行する（手元のビルドは `app_icon.png` かスクリプトが `app.ico` より新しいと自動で実行し、GitHub Actions では実行しない）。

テストは MSTest 4.x を Microsoft.Testing.Platform (MTP) で動かす。`--logger` など VSTest 専用の引数を渡すと、MTP はテストを1件も実行せずに終了するため使わない。

昇格、NTFS の機能、ネットワーク構成を必要とするテストが多く、環境によっては skip や失敗になる。失敗を環境依存と扱うのは、基点のコミット（`main` など）を別の worktree に取り出し、同じ失敗を再現できた場合だけとする。再現できなければリグレッションとして扱う。

実行されるテストは次の環境変数で変わる。どちらも `0` / `false` は未設定と同じ扱い。

| 変数 | 未設定時 | 設定時 |
|---|---|---|
| `ALPHAFS_SKIP_NETWORK_TESTS` | 管理共有へ到達できればネットワーク側も検証する | ネットワーク側を `Assert.Inconclusive` にする。ローカル側は先に実行されるため、リグレッションは検知できる。SMB 管理共有のない CI で使う |
| `ALPHAFS_ENABLE_MACHINE_STATE_TESTS` | 対象のテストを skip する | マシンの状態を恒久的に変えるテストを実行する。現在の対象は `HKLM` の `PendingFileRenameOperations` へ書き込む `AlphaFS_DirectoryInfo_MoveTo_DelayUntilReboot_Local_Success`。取り消せないため、その変更を意図する場合だけ設定する |

`RequireElevation` で守られたテストは、非昇格のプロセスでだけ skip される。GitHub のランナーは昇格しているため、手元の非昇格シェルで skip されたテストも CI では実行される。

## 設計

公開ファイルシステム API、パスの正規化、ネイティブ・COM 資源の寿命、トランザクション操作、配信の境界を変える前に [DESIGN.md](DESIGN.md) を読む。構成と、守るべき不変条件をまとめている。

上流から変わった公開 API は [README.md の Breaking Changes](README.md#breaking-changes-from-upstream-alphaleonisalphafs) が正本。特に `NetworkInfo`、`NetworkConnectionInfo`、`Shell32Info` は `IDisposable` なので、使うコードでは `using` で解放する。

## CI/CD

- `.github/workflows/publish.yml`: `main` のコミットに付けた軽量タグ `vX.Y.Z` の push で NuGet へ公開する。release ブランチと GitHub Release は使わない。認証は NuGet.org の Trusted Publishing が発行する短期資格情報で行うため、長期の NuGet API キーを作成・保存しない。
- `.github/workflows/dependency-validation.yml`: `main` への push と Dependabot の PR を検証する。Dependabot の自動マージはこの結果を条件にする。
