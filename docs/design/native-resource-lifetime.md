# ネイティブ資源の寿命

[DESIGN.md](../../DESIGN.md) の詳細。ネイティブハンドル、COM 参照、NetAPI バッファの所有者と解放の方式を示す。

## ネットワークと Shell の処理の流れ

1. `Host` や Shell 関連の API が、Win32 のネットワーク関数または COM ラッパーを呼ぶ。
2. 得られたデータを `NetworkInfo`、`NetworkConnectionInfo`、`Shell32Info` などのマネージド型へ投影する。`DfsInfo` と `ShareInfo` が公開するセキュリティ記述子は、NetAPI の結果バッファを解放する前に、自身が所有するメモリへ複製する。
3. COM 参照を保持する型は `IDisposable` を実装し、呼び出し側が `using` で解放する。

## 設計判断

| 判断 | 理由 | 代償 |
| --- | --- | --- |
| P/Invoke と SafeHandle による所有を使う | Windows 固有の機能を公開しつつ、例外時も確実に解放できる | 実装が Windows に固有で、Windows 上のテストが必要になる |
| COM を背後に持つ投影型を `IDisposable` にする | NativeAOT 互換のラッパーが、保持する COM 参照を予測できる時点で解放できる | 上流の API に対する破壊的変更になる |
