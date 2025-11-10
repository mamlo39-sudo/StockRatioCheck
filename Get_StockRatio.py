import oracledb
import datetime
import xlwings
import os
import tkinter
import tkinter.filedialog
import tkinter.messagebox
from sys import exit
import sys
import traceback
import sqlite3

# フィールド変数
# メッセージタイトル用文字列
Prgname = '在庫・棚位置取得プログラム'

# DB接続Client Instant Client 11.2 のパスを指定する
INSTANT_CLIENT_DIR = r"C:\app\product\11.2.0\client_1\bin"

# 製造ASSYMSTからASSYIDを取得するメソッド
def get_mfct_assyid(bAssyflg,strKey):

    if bAssyflg:
        strsql = "SELECT ASSYID, MAX(SI変更番号) FROM 製造ASSYMST WHERE SI部品番号2 = '" + str(strKey) + "' GROUP BY ASSYID "
    else:
        strsql = "SELECT ASSYID, MAX(SI変更番号) FROM 製造ASSYMST WHERE ユーザASSYCD = '" + str(strKey) + "' GROUP BY ASSYID "

    cursor.execute(strsql)
    Assydata = cursor.fetchone()

    if Assydata is not None:
        return Assydata[0],Assydata[1]
    else:
        return 0,0

# ASSYMSTからASSYIDを取得するメソッド
def get_tec_assyid(bAssyflg,strKey):
    
    if bAssyflg:
        strsql = "SELECT ASSYID, MAX(SI変更番号) FROM ASSYMST WHERE SI部品番号2 = '" + str(strKey) + "' GROUP BY ASSYID "
    else:
        strsql = "SELECT ASSYID, MAX(SI変更番号) FROM ASSYMST WHERE ユーザASSYCD = '" + str(strKey) + "' GROUP BY ASSYID "

    cursor.execute(strsql)
    Assydata = cursor.fetchone()

    if Assydata is not None:
        return Assydata[0],Assydata[1]
    else:
        return 0,0

# 技術ASSY構成MSTからASSY製品のリストを取得するメソッド
def get_tec_assy_list(assyid,revision):

    strsql =("SELECT B.SI部品番号2 " +
             "FROM 技術ASSY構成MST A " +
             "left join (select distinct ASSYID,SI部品番号2 from ASSYMST) B on A.部品ID = B.ASSYID " +
             "WHERE A.ASSYID = '" + str(assyid) + "' And A.SI整理変更番号 = " + str(revision) + " " +
             "And A.削除F Is Null AND A.代替NO = 1 AND A.部品区分 = 'A'"
            )
    
    cursor.execute(strsql)
    AssyList = cursor.fetchall()

    return AssyList

# 製造ASSY構成MSTから1階層分の部品一覧を取得するメソッド
def get_part_list(assyid,revision):
    
    global strUser

    # 格納しなおし用の配列を宣言
    rePartList = list()

    # データを取得
    strsql = ("SELECT 'ユーザ',B.優先部品CD2,B.固有部品名,C.現在在庫数,C.棚位置 " +
              "FROM 製造ASSY構成MST A " +
              "left join 部品名MST B on A.部品ID = B.部品ID " +
              "left join 部品情報1MST C on A.部品ID = C.部品ID " +
              "WHERE A.ASSYID = " + str(assyid) + " And A.SI整理変更番号 = " + str(revision) +
              " And A.削除F Is Null AND A.代替NO = 1 AND A.部品区分 = 'P' "
            )
    
    cursor.execute(strsql)
    PartList = cursor.fetchall()

    for partdata in PartList:
        partdata = list(partdata)
        partdata[0] = strUser
        partdata[1] = '\''+str(partdata[1])
        if partdata[4] is not None:
            partdata[4] = '\''+str(partdata[4])
        else:
            partdata[4] = ''
        rePartList.append(partdata)

    return rePartList

# 製造ASSY構成MSTから部品の一覧を取得
def Parts_list_M(strAssycd,bflg):
    
    strAssyid,siCNo = get_mfct_assyid(bflg,strAssycd)

    if strAssyid is not None and strAssyid != 0:
        AllPart_list.extend(get_part_list(strAssyid,siCNo))

# 技術ASSY構成MSTからASSY部品を取得して部品一覧取得メソッドを実行
def Parts_list_G(strAssycd,bflg):
    
    strAssyid,siCNo = get_tec_assyid(bflg,strAssycd)

    if strAssyid is not None and strAssyid != 0:

        SiNo_List = get_tec_assy_list(strAssyid,siCNo)

        for SiNo in SiNo_List:
            Parts_list_M(SiNo[0],True)
            Parts_list_G(SiNo[0],True)

# ファイル選択ダイアログの表示設定
fTyp = [("","xls"),("","xlsx")]
iDir = os.path.abspath(os.getcwd())

# 読み込むExcelファイルのパスの取得
tkinter.messagebox.showinfo(Prgname,'ユーザ・Assyコードの一覧の場所を指定してください')
read_path = tkinter.filedialog.askopenfilename(filetypes = fTyp,initialdir = iDir,initialfile='')

# 必要な値が指定されていなかったら処理終了
if len(read_path) == 0:
    tkinter.messagebox.showinfo(Prgname,'読込ファイルが指定されていません。\n処理を終了します。')
    exit()

# ファイル名用に年月日時間を文字列で取得
strnow = datetime.datetime.now().strftime("%Y%m%d")
ifile = "部品在庫・棚位置一覧_" + strnow +".xlsx"

# Excelファイル出力先のパスの取得
tkinter.messagebox.showinfo(Prgname,'出力するExcelファイルの場所を指定してください')
put_path = tkinter.filedialog.asksaveasfilename(filetypes = fTyp,initialdir = iDir,initialfile=ifile)

# 必要な値が指定されていなかったら処理終了
if len(put_path) == 0:
    tkinter.messagebox.showinfo(Prgname,'ファイル出力先が指定されていません。\n処理を終了します。')
    exit()

# Thickモードを有効化
try:
    oracledb.init_oracle_client(lib_dir=INSTANT_CLIENT_DIR)
except oracledb.Error as e:
    tkinter.messagebox.showerror(Prgname,f"Thickモードの有効化に失敗しました: {e}")
    exit()

# 接続情報の設定
dsn = oracledb.makedsn('XXXXXX','1521','XXXXXX')

# 接続
try:
    # excelアプリの非表示を設定
    app = xlwings.App(visible=False,add_book=False)
    
    # DBに接続
    connection = oracledb.connect(
        user="XXXX",
        password="XXXX",
        dsn=dsn
    )

    # カーソルを作成
    cursor = connection.cursor()

    # ユーザ・Assyコード一覧を読み込む
    src_wb = app.books.open(read_path)
    src_sht = src_wb.sheets.active

    last_row = src_sht.range('A' + str(src_sht.cells.last_cell.row)).end('up').row
    src_list = src_sht.range('A1:B'+str(last_row)).value

    if src_list[0][0] == 'ユーザー' and src_list[0][1] == 'Assyコード':

        # 部品構成一覧格納用の変数を宣言しておく
        AllPart_list = list()    

        for src_tmp in src_list:
            if src_tmp[0] != 'ユーザー' :
                if src_tmp[0] != 'ﾊﾟﾅｿﾆｯｸ':
                    strUser = 'ﾊﾟﾅｿﾆｯｸ以外'
                else:
                    strUser = src_tmp[0]
                # 空白とハイフンを削除
                get_AssyCd = str(src_tmp[1]).replace(" ", "").replace("　", "").replace("-", "").replace("ー", "")

                # 構成部品一覧を取得
                Parts_list_M(get_AssyCd,False)
                Parts_list_G(get_AssyCd,False)

        if len(AllPart_list) > 0:

            # 一時的にsqlieteに格納して集計する
            conn = sqlite3.connect(':memory:') 
            sql_cursor = conn.cursor()

            # テーブルを作成
            sql_cursor.execute('''
                            CREATE TABLE tmp (
                            user TEXT,
                            partcd TEXT,
                            partname TEXT,
                            stock INTEGER,
                            shelf TEXT)
                            ''')
            
            # データを挿入
            sql_cursor.executemany("INSERT INTO tmp VALUES (?, ?, ?, ?, ?)", AllPart_list)
            conn.commit()

            # 集計
            sql = 'select user,partcd,partname,sum(stock),shelf from tmp group by user,partcd,partname,shelf order by partcd,shelf,user'
            sql_cursor.execute(sql)
            reList = sql_cursor.fetchall()

            # 確認用にファイルに出力してみる
            file_path = 'stokdata.db'
            conn_file = sqlite3.connect(file_path)
            file_cursor = conn_file.cursor()

            file_cursor.execute('''
                            CREATE TABLE tmp (
                            user TEXT,
                            partcd TEXT,
                            partname TEXT,
                            stock INTEGER,
                            shelf TEXT)
                            ''')
            
            file_cursor.executemany("INSERT INTO tmp VALUES (?, ?, ?, ?, ?)", reList)
            conn_file.commit()
            conn_file.close()

            # sqliteの接続をクローズ
            conn.close()

            # Excelファイルを作成
            wb = app.books.add()
            sh = wb.sheets[0]

            # ヘッダーを設定
            sh.range('A1').value = ['ユーザ','部品CD','固有部品名','在庫数','棚位置']

            # マスタデータを設定
            sh.range('A2').value = reList

            # 列の幅を値に合わせて調整
            sh.autofit(axis='columns')
            sh.range('A:E').autofit()

            # Excelを保存
            wb.save(put_path)

        else:
            tkinter.messagebox.showinfo(Prgname,'指定されたASSYコードでデータが取得できませんでした。\n入力ミスがないか確認してください。\n処理を終了します。')
    else:
        tkinter.messagebox.showinfo(Prgname,'読み込まれたファイルが指定のフォーマットではありません。\n指定ミスがないか確認してください。\n処理を終了します。')
    
except oracledb.Error as e:
    error_obj, = e.args
    tkinter.messagebox.showerror(Prgname,f"データベース接続エラー: {error_obj.message}")
except Exception as ex:
    tkinter.messagebox.showerror('致命的なエラー', f"処理中にエラーが発生しました: {ex}")

    # 現在の例外情報を含むTracebackオブジェクトを取得
    exc_type, exc_obj, exc_tb = sys.exc_info() 
    
    # tracebackオブジェクトから、スタックトレースの最後のフレーム（エラーが発生した場所）を取得
    # tb_lineno は、そのフレームでの行番号を示します。
    last_frame = traceback.extract_tb(exc_tb)[-1]
    
    file_name = last_frame.filename
    line_number = last_frame.lineno
    function_name = last_frame.name
    
    print("--- エラー詳細 ---")
    print(f"エラー内容: {ex}")
    print(f"ファイル名: {file_name}")
    print(f"関数名: {function_name}")
    print(f"エラー行数: {line_number}")
finally:
    # DB接続を切断
    if 'connection' in locals():connection.close()
    # Excelのプロセスを終了
    if 'wb' in locals(): wb.close()
    if 'src_wb' in locals(): src_wb.close()
    if app: app.quit()