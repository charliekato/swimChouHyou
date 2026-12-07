# 水泳大会帳票作成プログラム

インクルーシブ大会の種目別競技結果を出すために作成した。
SeikoHelper の一部であったものをこちらで独立してgit 管理することにした。


## create_ranking4inclusive.py
種目別競技結果をpoint順(time順ではなく)に作成するパイソンプログラム
create_ranking.config というconfig file が必要。
config file の中身は　create_ranking.config.example にある。
また、templatesサブディレクトリーにある種目別競技結果インクルーシブ大会用.xlsx
が必要。

### create_ranking.config.example
このファイルをcreate_ranking.config にコピーして必要事項を書き換えて流す。
### templates/種目別競技結果インクルーシブ大会用.xlsx
テンプレートファイル。


### necessary python package
* pywin32
* pyodnc
* openpyxl

### gui.py
フロントエンド。config ファイルを作り、create_ranking4inclusive.py をバックグラウンドで流してくれる。


