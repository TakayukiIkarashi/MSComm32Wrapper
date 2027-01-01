# MSComm32Wrapper

QR コードリーダーを使うための COM コンポーネントです。VB6 で開発した DLL のため、レジストリに登録して利用します。

<p align="center">
<a href="docs/img/cover.png"><img src="docs/img/cover.png" alt="MSComm32Wrapper の表紙。リーダーからアプリまでのつながりの図" width="100%"></a>
</p>

<table>
<tr>
<td width="50%" valign="top">
<a href="docs/img/structure.png"><img src="docs/img/structure.png" alt="QRコードリーダー、COMポート、MSCOMM32.OCX、MSComm32Wrapper.dll、アプリのつながりの図" width="100%"></a><br>
<b>しくみ</b><br>RS232C（COM ポート）の通信を MSCOMM32.OCX で行い、呼び出し側には簡単な形で渡します。
</td>
<td width="50%" valign="top">
<a href="docs/img/settings.png"><img src="docs/img/settings.png" alt="QR設定で選べる項目と値の表" width="100%"></a><br>
<b>QR設定</b><br>ポート番号や通信速度は、設定画面で選びます。
</td>
</tr>
</table>

## 使い方

`MSComm32Wrapper.dll` を任意のフォルダに配置し、管理者として開いたコマンドプロンプトで次のコマンドを実行します。

    regsvr32 [MSComm32Wrapper.dllのフルパス]

レジストリから削除する場合は、次のコマンドを実行します。

    regsvr32 /u [MSComm32Wrapper.dllのフルパス]

## 呼び出しの例（VB6）

[`frmTest.frm`](frmTest.frm) の呼び出し方をまとめた例です。

```vb
Dim acw As Object
Set acw = CreateObject("MSComm32Wrapper.MSComm32")

acw.ShowQRSettingsForm      ' QR設定の画面を開く
acw.PortOpen = True         ' COM ポートを開く
Debug.Print acw.TextData    ' 読み取った文字列
acw.PortOpen = False        ' COM ポートを閉じる
```

## 要るもの

- Windows
- `MSCOMM32.OCX`（登録されていること）
- DLL の登録と削除には、管理者の権限

## ソースからビルドする場合

`MSComm32Wrapper.vbp` は `..\..\common\inifileModule.bas` を参照していますが、このファイルはリポジトリに入っていません。そのため、このままではビルドできません。

<sub>図と表は、ソースコードをもとに作った説明の図で、画面の写真ではありません。画像を押すと大きく見られます。</sub>
