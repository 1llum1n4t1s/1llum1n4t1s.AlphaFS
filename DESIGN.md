# 1llum1n4t1s.AlphaFS 設計

## 目的と範囲

Win32 のファイルシステム、ボリューム、セキュリティ、トランザクション、SMB、DFS の機能を、`System.IO` に似た API で提供する Windows 専用の .NET ライブラリ。アーカイブ済みの上流コードを、拡張長パス、代替データストリーム、リンク、ネイティブバックアップ、TxF などの機能を保ったまま、.NET 11 と NativeAOT の利用者向けに保守する。

対象は `net11.0-windows`。プラットフォーム非依存の抽象化と、Windows 以外の実装は扱わない。

## 構成と責務

| 要素 | 場所 | 責務と境界 |
| --- | --- | --- |
| ファイルシステム API | `src/AlphaFS/Filesystem/` | `File`、`Directory`、`Path`、`FileInfo`、`DirectoryInfo` の公開面。パス処理、列挙、コピー・移動、リンク、ストリーム、トランザクション、Shell 連携 |
| デバイス・ボリューム API | `src/AlphaFS/Device/` | ドライブ、ボリューム、容量、デバイス、マウント操作。名前空間は意図して `Alphaleonis.Win32.Filesystem` を使う |
| ネットワーク API | `src/AlphaFS/Network/` | `Host`、SMB/DFS の照会、接続の割り当て、Network List Manager の COM 投影 |
| セキュリティ API | `src/AlphaFS/Security/` | トークン特権、アクセス制御、セキュリティ記述子の相互運用、CRC |
| ネイティブ境界 | `src/AlphaFS/**/Native Methods/` | 領域ごとの P/Invoke と COM の宣言。上位の API では宣言を重複させない |
| 寿命とエラー | `src/AlphaFS/Safe Handles/`、`src/AlphaFS/NativeError.cs` | ネイティブハンドルの所有と、Win32 エラーから例外への変換 |
| 検証 | `tests/AlphaFS.UnitTest/` | ローカル、ネットワーク、昇格、NTFS 固有、マシン状態に依存する動作の MSTest |

ソリューションは、パッケージ化するライブラリと x64 のテストの2プロジェクトからなる。

## API の構造

- 静的ファサード（`File`、`Directory`、`Path`）は `System.IO` の入口に対応する。Info オブジェクトは、パスやネイティブのメタデータを保持する。
- 大きな公開型は、操作の系統ごとに partial class のファイルへ分ける。正規化、ネイティブ呼び出し、エラー処理、共通オプションは共有のコアメソッドが担う。
- 通常版とトランザクション版のオーバーロードは同じコア処理に合流する。後者は `KernelTransaction` を対応する TxF の API へ渡す。

API は `System.IO` の完全な複製ではない。意図した差異は [README.md](README.md#breaking-changes-from-upstream-alphaleonisalphafs) に記載する。

## 詳細

- [ファイルシステム操作](docs/design/filesystem-operations.md): パスの正規化からネイティブ呼び出しまでの流れと、ツリーのコピー・移動の方式。
- [ネイティブ資源の寿命](docs/design/native-resource-lifetime.md): ハンドル、COM 参照、NetAPI バッファの所有と解放。
- [配信と依存更新](docs/design/release-and-dependencies.md): NuGet 公開の検証と、Dependabot の自動マージ。

## 不変条件

- 拡張パスは `MaxPathUnicode`（32,700 文字）まで扱う。通常形式と拡張形式を取り違えて渡さない。
- 不正なパスや拡張パスの正規化は、意図して `System.IO` より厳格に保つ。
- 再帰的なコピー・移動は、コピー元自身とその配下をコピー先にしない。リンクとしてコピーするリパースポイントの参照先へは入らない。
- エミュレートした移動は、移動先が完成してから移動元を削除する。置換の巻き戻しで、移動元と有効な移動先の両方を失わせない。
- ネイティブハンドルは SafeHandle 派生型が所有し、追跡されない生の寿命管理に置き換えない。
- ネットワークの結果オブジェクトは、解放後の NetAPI バッファを指すポインターを保持しない。
- `NetworkInfo`、`NetworkConnectionInfo`、`Shell32Info` は COM 資源を保持するため `IDisposable` を保つ。
- 通常版とトランザクション版の挙動の差は、トランザクションの境界だけとする。
- `SetAccessControl` の既定は DACL だけを書く。所有者、グループ、SACL は `AccessControlSections` を取るオーバーロードで書く。`BackupFileStream` は全セクションを対象とする。
- `System.Security.Permissions` への直接参照を保つ。`NativeError` が `ERROR_BAD_RECOVERY_POLICY` で投げる `PolicyException` が、このパッケージへ型フォワードされているため。
- ライブラリに `PlatformTarget` を固定しない。固定すると Arm64 ネイティブのプロセスが読み込めなくなる。テストホストは x64 なので、他のアーキテクチャの動作はテストだけでは保証されない。
- P/Invoke の対象は System32 の DLL に限る。アプリケーションフォルダーの同名 DLL を読み込まないよう、アセンブリ全体の `DefaultDllImportSearchPaths` で検索先を System32 に固定しているため、それ以外の DLL は見つからない。
- 内部の処理を OS バージョンで分岐させない。対応 OS では常に同じ経路になり、互換モードで古い OS と報告されたときだけ挙動が変わるため。`OperatingSystem` と `EnumOsName` は利用者向けの公開型として残す。

ビルド、テスト、環境依存テストの扱いは [AGENTS.md](AGENTS.md) に記載する。
