# -*- coding: utf-8 -*-
"""Build the ja->zh sample markdown for テーブル定義書."""
import json
import os
import re
import sys
import warnings

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _gen import to_zh, pair  # noqa: E402

warnings.filterwarnings('ignore')

BASE = r'D:\deepseek_harness\curb_harness'
DOC = BASE + r'\svn workspace\40_開発資料\テーブル定義書'
XL_T = DOC + r'\01_テーブル定義書（トランザクション）.xlsx'
XL_M = DOC + r'\01_テーブル定義書（マスタ・システム制御）.xlsx'
SQL_T = DOC + r'\DDL\トランザクション\T2010_HATCHU_HEADER.sql'
SQL_M = DOC + r'\DDL\M0010_SHOHIN.sql'
HERE = os.path.dirname(os.path.abspath(__file__))
RAW = os.path.join(HERE, 'm0010_raw.json')
OUT = BASE + r'\translations\ja-zh\テーブル定義書_サンプル.md'

_val = lambda v: ('' if v is None else str(v).strip())
_seen = set()
LINK_TEXT = 'テーブル一覧へ'


def _date(v):
    if hasattr(v, 'strftime'):
        return v.strftime('%Y-%m-%d')
    return _val(v)


def row_meta(ws):
    """Read 作成者/作成日/更新者/更新日 by label, wherever they sit on rows 1-2."""
    out = {}
    for r in (1, 2):
        for c in range(1, min(ws.max_column, 40) + 1):
            lab = _val(ws.cell(r, c).value)
            if lab in ('作成者', '作成日', '更新者', '更新日'):
                for c2 in range(c + 1, min(c + 6, ws.max_column) + 1):
                    v = ws.cell(r, c2).value
                    if _val(v):
                        out[lab] = _date(v)
                        break
    return out


def table_index(wb):
    """テーブル一覧: 論理名(C) -> 物理名(G)."""
    idx = {}
    if 'テーブル一覧' not in wb.sheetnames:
        return idx
    ws = wb['テーブル一覧']
    for r in range(6, ws.max_row + 1):
        logi, phys = _val(ws.cell(r, 3).value), _val(ws.cell(r, 7).value)
        if logi and phys:
            idx.setdefault(logi, phys)
    return idx


def sv(v):
    """Sanitise a value for a Markdown table cell."""
    return _val(v).replace('\r', '').replace('\n', '<br>').replace('|', '\\|')


def zh_of(ja):
    """First occurrence -> 中文（日文）, later -> 中文 only."""
    if not ja:
        return '—'
    zh = to_zh(ja) or ja
    key = (zh, ja)
    if key in _seen:
        return zh
    _seen.add(key)
    return pair(ja, zh) if zh != ja else ja


def precision_of(dtype):
    m = re.search(r'\((\d+)\s*,\s*(\d+)\)', _val(dtype))
    return m.group(2) if m else '—'


# ---------------------------------------------------------------- sources
def load_t2010():
    wb = openpyxl.load_workbook(XL_T, data_only=True)
    idx = table_index(wb)
    ws = None
    for name in wb.sheetnames:
        if name.startswith(('表紙', '変更', '改定', 'テーブル一覧', '★', '一覧', '入力規則')):
            continue
        s = wb[name]
        if _val(s['C1'].value) == 'T2010_HATCHU_HEADER':
            ws = s
            break
    rows = []
    for r in range(6, 63):
        g = [ws.cell(r, c).value for c in range(1, 17)]
        if not _val(g[0]) and not _val(g[1]):
            continue
        rows.append(dict(
            no=_val(g[0]), phys=_val(g[1]), logi=_val(g[2]),
            dtype=_val(g[3]), dlogic=_val(g[4]), dlen=_val(g[5]),
            nn=_val(g[6]), pk=_val(g[7]), dflt=_val(g[8]),
            gen=_val(g[9]), kname=_val(g[10]), reftbl=_val(g[11]),
            refcol=_val(g[12]), grp=_val(g[13]), desc=_val(g[14]),
            note=_val(g[15]),
        ))
    lm = row_meta(ws)
    phys = _val(ws['C1'].value)
    if not phys or phys.startswith('='):
        phys = idx.get(ws.title, phys)
    logi = _val(ws['C2'].value)
    if not logi or logi.startswith('='):
        logi = ws.title
    meta = dict(phys=phys, logi=logi,
                desc='' if _val(ws['C3'].value) in ('', LINK_TEXT) else _val(ws['C3'].value),
                sheet=ws.title, m=lm)
    wb.close()
    return rows, meta


def load_m0010():
    rows = json.load(open(RAW, encoding='utf-8'))
    wb = openpyxl.load_workbook(XL_M, data_only=True)
    ws = wb['商品情報マスタ']
    lm = row_meta(ws)
    meta = dict(phys=_val(ws['C1'].value), logi=_val(ws['C2'].value),
                desc='' if _val(ws['C3'].value) in ('', LINK_TEXT) else _val(ws['C3'].value),
                sheet=ws.title, m=lm)
    wb.close()
    return rows, meta


def read_sql(path):
    with open(path, encoding='utf-8-sig') as f:
        return f.read().splitlines()


def ddl_columns(lines):
    out, inside = [], False
    for i, ln in enumerate(lines):
        if re.match(r'\s*CREATE TABLE', ln, re.I):
            inside = True
            continue
        if not inside:
            continue
        if re.match(r'\s*\)\s*;?\s*$', ln):
            inside = False
            continue
        m = re.match(r'\s*,?\s*([A-Z0-9_]+)\s+(.+)$', ln)
        head = re.sub(r'^\s*,?\s*', '', ln).upper()
        if m and not re.match(r'(PRIMARY|KEY|INDEX|CONSTRAINT|UNIQUE)\b', head):
            out.append((i, m.group(1), m.group(2)))
    return out


def annotate_ddl(lines, name2zh):
    cols = ddl_columns(lines)
    idx = {c[0]: c[1] for c in cols}
    res = []
    for i, ln in enumerate(lines):
        phys = idx.get(i)
        if phys:
            zhx = name2zh.get(phys, '')
            tail = ('  -- ' + zhx) if zhx else '  -- （表定义书未记载）'
            res.append(ln + tail)
        else:
            res.append(ln)
    return res


def main():
    t_rows, t_meta = load_t2010()
    m_rows, m_meta = load_m0010()

    t_phys = [r['phys'] for r in t_rows]
    m_phys = [r['phys'] for r in m_rows if r['phys']]

    name2zh = {}
    for r in t_rows + m_rows:
        if r['phys'] and r['logi']:
            name2zh.setdefault(r['phys'], to_zh(r['logi']) or r['logi'])

    sql_t, sql_m = read_sql(SQL_T), read_sql(SQL_M)
    dt, dm = ddl_columns(sql_t), ddl_columns(sql_m)
    t_ddl_names = [p for _, p, _ in dt]
    m_ddl_names = [p for _, p, _ in dm]
    t_doc_only = [r['phys'] for r in t_rows if r['phys'] and r['phys'] not in t_ddl_names]
    m_doc_only = [p for p in m_phys if p not in m_ddl_names]

    md = []
    A = md.append

    # ------------------------------------------------------------ header
    A('# テーブル定義書 — 抽样对照（中文）')
    A('')
    A('> 原文：`テーブル定義書\\01_テーブル定義書（トランザクション）.xlsx`、'
      '`テーブル定義書\\01_テーブル定義書（マスタ・システム制御）.xlsx` ／ 译文版本 1.0')
    A('>')
    A('> 译文说明：物理名、数据类型、位数、默认值、主键标志一律照抄原文，不译不改；逻辑名（日文）译为中文，'
      '同一逻辑名**首次出现**时写成「中文（日文）」，其后只写中文。原文单元格为空时表中写 `—`。')
    A('')

    # ------------------------------------------------------------ 0
    A('## 0. 本书结构说明')
    A('')
    A('「テーブル定義書」（表定义书）是一表一 sheet 的 Excel 文档：每张 sheet 顶部三行是表级元信息'
      '（物理名 / 逻辑名 / 表说明），第 4〜5 行是两行表头，第 6 行起为字段明细。'
      '除各表 sheet 外，工作簿另有若干固定 sheet 承载跨表信息。')
    A('')
    A('主源工作簿 `01_テーブル定義書（トランザクション）.xlsx` 共 59 个 sheet：')
    A('')
    A('| # | sheet 名 | 作用 |')
    A('|---|---|---|')
    role_map = {
        '表紙': '封面：系统名「和光フロントシステム(Front)」、文档名、版本 0.1、作成日 2023-03-16',
        '変更履歴': '变更履历：谁在何时改了什么',
        '改定履歴': '修订履历：版本级改订记录',
        'テーブル一覧': '表一览：項番 / 分野 / 逻辑表名 / 種別 / 表编号 / 物理表名（短）/ 物理表名 / 说明',
        '★型桁テンプレート': '型・位数模板与物理名转写约定（番号＝NO、コード＝CD、フラグ＝FLG、区分＝KBN、〜名＝MEI）',
        '一覧': '全字段清单（1683 行）：項番/逻辑表名/物理表名/物理名/逻辑名/型/位数/NOT NULL/主键/默认值/汎用マスタ/约束/参照先/说明/备注',
        '入力規則': '输入规则：下拉选项（区分・标志的取值清单）定义来源',
        'DBアクセス履歴': 'DB 访问履歴：程序对表的访问记录（非表定义）',
    }
    wb_t = openpyxl.load_workbook(XL_T, data_only=True)
    idx_t = table_index(wb_t)
    for i, name in enumerate(wb_t.sheetnames, 1):
        if name in role_map:
            role = role_map[name]
        else:
            role = f'表定义：`{idx_t.get(name, "（表一覧未登録）")}`（{name}）'
        A(f'| {i} | {name} | {role} |')
    wb_t.close()
    A('')
    A('**注意：本书没有「索引」「外部結合（外键）」「トリガ」「初期データ」sheet。**'
      '索引信息只体现为每张表末尾的 PRIMARY KEY 行；外键信息只体现为字段行上的'
      '「参照制約（约束名 / 参照先テーブル / 参照先カラム）」三列，且本系统这两列基本为空（见 1.4、2.4）。'
      '这一点决定了第 4 节的结论。')
    A('')
    A('第 2 节的主源 `01_テーブル定義書（マスタ・システム制御）.xlsx` 共 63 个 sheet，结构相同'
      '（`表紙` `変更履歴` `改定履歴` `入力規則` `一覧` `テーブル一覧` + 一表一 sheet）：'
      '`商品情報マスタ` `ECサイトマスタ` `上代単価履歴マスタ` `標準仕入単価履歴マスタ` `原価率履歴マスタ` '
      '`売仕掛率履歴マスタ` `商品別色マスタ` `商品別サイズマスタ` `部材構成表マスタ` `セット品構成マスタ` '
      '`商品添付資料マスタ` `JANコードマスタ` `SKUマスタ` `EC添付画像マスタ` `商品情報画面項目マスタ` '
      '`店番マスタ` `部門マスタ` `在庫管理店番ユニットマスタ` `詰合せ商品構成マスタ` `仕入先追加情報マスタ` '
      '`取説マスタ` `当月管理マスタ` `休業日マスタ` `消費税率切替管理マスタ` `レートマスタ` `センター店外便マスタ` '
      '`区分別送品対象店番マスタ` `EC掲載商品マスタ` `EC掲載日マスタ` `目的マスタ` `プログラムマスタ` '
      '`プログラム権限マスタ` `メニュー設定マスタ` `メニュー構成マスタ` `ロールマスタ` '
      '`アプリケーションログファイル` `プリンタマスタ` `担当者プリンタマスタ` `メッセージマスタ` '
      '`業務日付マスタ` `SPA基本セキュリティグループ設定` `実行セキュリティマスタ` '
      '`フロント_アパレボ型桁変換マスタ` `フロント_アパレボ型桁KEY項目マスタ` `機能別倉庫設定マスタ` '
      '`機能別在庫更新設定` `機能別在庫更新設定_設定値` `在庫更新管理テーブル` `グループ通知設定マスタ` '
      '`通知内容マスタ` `採番更新フラグ` `採番管理` `bkバーコードマスタ` `bk詰合せ品構成マスタ` '
      '`bk値札税額履歴マスタ` `bkテーブル一覧` `bk商品情報マスタ`（`bk*` 为备份 sheet）。')
    A('')

    # ------------------------------------------------------------ 1
    A('## 1. 表 T2010_HATCHU_HEADER')
    A('')
    A('### 1.1 表属性')
    A('')
    pk = [r['phys'] for r in t_rows if r['pk']]
    A('| 项目 | 内容 |')
    A('|---|---|')
    A(f'| 物理名 | `{t_meta["phys"]}` |')
    A(f'| 逻辑名 | {pair(t_meta["logi"], to_zh(t_meta["logi"]) or "订货头事务表")} |')
    A('| 用途（テーブル説明） | **未记载**——C3 只有返回链接文字「テーブル一覧へ」，'
      '`テーブル一覧` 第 52 行（No.47、分野＝業務）備考栏亦空 |')
    A('| 记录数级 | **未记载**（无「件数」「レコード数」栏） |')
    A('| 生命周期 | **未记载**（无「保存期間」「アーカイブ」栏） |')
    A('| 是否分区 | **未记载**（无分区栏；DDL 亦无 PARTITION 子句） |')
    A(f'| 主键 | `{", ".join(pk)}`（H 列「主キー」＝○ 共 {len(pk)} 列，与 DDL 末尾 PRIMARY KEY 一致） |')
    A(f'| 字段行数 | sheet 第 6〜62 行共 {len(t_rows)} 行 / DDL `CREATE TABLE` 定义 {len(dt)} 列 |')
    A(f'| 管理信息 | 作成者 {t_meta["m"].get("作成者", "—")}（{t_meta["m"].get("作成日", "—")}）、'
      f'更新者 {t_meta["m"].get("更新者", "—")}（{t_meta["m"].get("更新日", "—")}）— 第 1・2 行 J〜M 列 |')
    A('')

    A('### 1.2 字段定义')
    A('')
    A(f'共 {len(t_rows)} 个字段（原 sheet 第 6〜62 行，一行不少）。「位数」取自 F 列データ長；'
      '「精度」为类型中小数点后位数（原文没有则 `—`）；「备注」合并 N 列グループ見出し、'
      'O 列カラム説明、P 列変更履歴。')
    A('')
    A('| No | 物理名 | 逻辑名 | 类型 | 位数 | 精度 | NOT NULL | 主键 | 默认值 | 备注 |')
    A('|---:|---|---|---|---:|---:|:--:|:--:|---|---|')
    for r in t_rows:
        note = ' / '.join(x for x in (r['desc'], r['note'],
                                      f'汎用マスタ:{r["gen"]}' if r['gen'] else '') if x)
        A('| {no} | `{phys}` | {logi} | {typ} | {ln} | {prec} | {nn} | {pk} | {dflt} | {note} |'.format(
            no=r['no'], phys=r['phys'] or '—', logi=sv(zh_of(r['logi'])),
            typ=sv(r['dtype']) or '—', ln=sv(r['dlen']) or '—', prec=precision_of(r['dtype']),
            nn='NOT NULL' if r['nn'] else '—', pk='PK' if r['pk'] else '—',
            dflt=sv(r['dflt']) or '—', note=sv(note) or '—'))
    A('')

    A('### 1.3 索引')
    A('')
    A('| 索引名 | 种类 | 构成列 | 出处 |')
    A('|---|---|---|---|')
    A(f'| （DDL 自动生成名） | PRIMARY KEY | `{", ".join(pk)}` | sheet H 列＝○／DDL `PRIMARY KEY({",".join(pk)})` |')
    A('')
    A('原文**没有索引 sheet，也没有「索引」列**：57 行里唯一能读出的索引信息就是 H 列主键标志；'
      'DDL 文件也只有 PRIMARY KEY，没有一条 `CREATE INDEX`。因此样张只能记录主键——'
      '这是原文的信息缺失，不是抽样遗漏。')
    A('')

    A('### 1.4 约束与外键')
    A('')
    gens = [r for r in t_rows if r['gen']]
    nns = [r['phys'] for r in t_rows if r['nn']]
    dflts = [r for r in t_rows if r['dflt']]
    fks = [r for r in t_rows if r['reftbl'] or r['kname']]
    A('| 约束种类 | 数量 | 明细（证据字段名） |')
    A('|---|---:|---|')
    A(f'| 主键（PRIMARY KEY） | {len(pk)} 列 | {", ".join("`" + p + "`" for p in pk)}（H 列○） |')
    A(f'| NOT NULL | {len(nns)} 列 | {", ".join("`" + p + "`" for p in nns)}（G 列○） |')
    A(f'| 默认值（DEFAULT） | {len(dflts)} 列 | '
      f'{", ".join("`" + r["phys"] + "` = " + r["dflt"] for r in dflts)}（I 列） |')
    A(f'| 汎用マスタ（代码表参照） | {len(gens)} 列 | '
      f'{", ".join("`" + r["phys"] + "`→" + r["gen"] for r in gens)}（J 列，非物理外键） |')
    A(f'| 物理外键（FOREIGN KEY） | {len(fks)} | 参照制約的 K/L/M 三列（约束名／参照先テーブル／参照先カラム）**全为空** |')
    A('')
    A('原文的「外键」不是 SQL 层 FOREIGN KEY，而是「汎用マスタ（`M0800_HANYO`）代码」这种应用层引用：'
      'J 列只写代码体系（`WK001`、`TK003`、`NK001`、`NF001`、`NF002`、`HS003` 等），不写具体行；'
      'DDL 中亦无任何 `FOREIGN KEY` / `CONSTRAINT` 子句。')
    A('')

    A('### 1.5 更新来源')
    A('')
    A('表定义书本身**没有「更新元プログラム」栏**。下表是从 `40_開発資料\\論理設計書` 各规格书的'
      '「入出力テーブル・ファイル」清单里检索出含 `T2010_HATCHU_HEADER` 的程序（即候选写入方），'
      '★ 为画面 INPUT 型（必定 INSERT/UPDATE），其余多为参照或未区分读写：')
    A('')
    for line in [
        '- ★ `3.発注・入荷\\【GOR100010M10】画面処理仕様書_発注入力.xlsx` — 发注输入画面，生成发注ヘッダー',
        '- ★ `3.発注・入荷\\【GOR100030M10】画面処理仕様書_発注承認.xlsx` — 承认/解除（`RIREKI_NO` 追加的主要来源）',
        '- ★ `3.発注・入荷\\【GOR100040M10】画面処理仕様書_納入日・予定数量・納入場所変更.xlsx` — 改交付日/数量/地点',
        '- ★ `3.発注・入荷\\【GOR100050M10】画面処理仕様書_入荷予定・実績＆B品処理指示.xlsx`',
        '- ★ `3.発注・入荷\\【GOR100060M10】画面処理仕様書_本館入荷入力.xlsx`',
        '- ★ `3.発注・入荷\\【GOR100090M10】画面処理仕様書_仕入・預り入品伝票処理（即伝）.xlsx`',
        '- `3.発注・入荷\\【GOR100020M10】画面処理仕様書_発注・入荷予定一覧.xlsx` — 一览，主要只读',
        '- `3.発注・入荷\\【GOR100240M10】画面処理仕様書_不良品報告指示.xlsx`',
        '- `3.発注・入荷\\【BOR100150B10】バッチ処理仕様書_入荷予定データ送信（F→WMS）.xlsx` — 批处理，读出后转发 WMS',
        '- `3.発注・入荷\\【TOR100120R10】帳票仕様書_注文書PDF作成.xlsx` — 帐票，只读',
        '- `0.共通部品\\【GCO200010M00】画面処理仕様書_ トランザクション共通検索_入荷予定トラン.xlsx`、'
        '`【GCO200050M00】画面処理仕様書_ トランザクション共通検索_発注トラン.xlsx`、'
        '`【GCO1000xxMxx】画面処理仕様書_ トランザクション共通検索.xlsx` — 共通检索，只读',
    ]:
        A(line)
    A('')
    A('同一张表被 8 个以上画面触碰，而规格书只列「入出力テーブル」不区分读写，'
      '因此**无法从原文确定「哪一列由哪个画面写入」**——见第 4 节第 6 条。')
    A('')

    # ------------------------------------------------------------ 2
    A('## 2. 表 M0010_SHOHIN')
    A('')
    A('### 2.1 表属性')
    A('')
    mpk = [r['phys'] for r in m_rows if r['pk']]
    A('| 项目 | 内容 |')
    A('|---|---|')
    A(f'| 物理名 | `{m_meta["phys"]}` |')
    A(f'| 逻辑名 | {pair(m_meta["logi"], to_zh(m_meta["logi"]) or "商品信息主数据")} |')
    A('| 用途（テーブル説明） | **未记载**——C3 只有返回链接文字「テーブル一覧へ」；'
      '用途只能由表名与 486 个字段推定：商品主数据本体 + EC 站点扩展 |')
    A('| 记录数级 | **未记载**（テーブル一覧 无件数栏） |')
    A('| 生命周期 | **未记载**（无保存期間栏；虽有 `有効期間開始日`/`有効期間終了日`，那是业务有效期间，不是归档策略） |')
    A('| 是否分区 | **未记载**（DDL 无 PARTITION） |')
    A(f'| 主键 | `{", ".join(mpk)}`（P 列○ 仅 1 列，与 DDL `PRIMARY KEY({",".join(mpk)})` 一致） |')
    A(f'| 字段行数 | sheet 第 6〜491 行共 {len(m_rows)} 行，其中 {len(m_phys)} 行有物理名、'
      f'{len(m_rows) - len(m_phys)} 行只有項番和日文逻辑名；DDL 定义 {len(dm)} 列 |')
    A(f'| 管理信息 | 作成者 {m_meta["m"].get("作成者", "—")}（{m_meta["m"].get("作成日", "—")}）、'
      f'更新者 {m_meta["m"].get("更新者", "—")}（{m_meta["m"].get("更新日", "—")}）— 第 1・2 行 R〜U 列 |')
    A('')

    A('### 2.2 字段定义')
    A('')
    A(f'共 {len(m_rows)} 行（原 sheet 第 6〜491 行，一行不少）。原文这一张 sheet 同时列了 4 套类型：'
      '`フロント`物理型（D 列）/ 逻辑型（E 列）、`アパレボ`物理型（G 列）/ 逻辑型（H 列）；'
      '本表「类型」列采用**フロント物理型**（即 DDL 的实际类型），「位数」取 I 列データ長。'
      'No.271〜486 中大量行原文未给物理名/类型（EC 扩展、预留、已删除字段），照抄为 `—`。')
    A('')
    A('| No | 物理名 | 逻辑名 | 类型 | 位数 | 精度 | NOT NULL | 主键 | 默认值 | 备注 |')
    A('|---:|---|---|---|---:|---:|:--:|:--:|---|---|')
    for r in m_rows:
        parts = []
        if r['desc']:
            parts.append(r['desc'])
        if r['note']:
            parts.append(r['note'])
        if r['gen']:
            parts.append(f'汎用マスタ:{r["gen"]}')
        if r['fk']:
            parts.append(f'参照:{r["fk"]}')
        if r['nodel']:
            parts.append('削除不可')
        A('| {no} | `{phys}` | {logi} | {typ} | {ln} | {prec} | {nn} | {pk} | {dflt} | {note} |'.format(
            no=r['no'], phys=r['phys'] or '—', logi=sv(zh_of(r['logi'])),
            typ=sv(r['dtype']) or '—', ln=sv(r['dlen']) or '—', prec=precision_of(r['dtype']),
            nn='NOT NULL' if r['nn'] else '—', pk='PK' if r['pk'] else '—',
            dflt=sv(r['dflt']) or '—', note=sv(' / '.join(parts)) or '—'))
    A('')

    A('### 2.3 索引')
    A('')
    A('| 索引名 | 种类 | 构成列 | 出处 |')
    A('|---|---|---|---|')
    A(f'| （DDL 自动生成名） | PRIMARY KEY | `{", ".join(mpk)}` | sheet P 列○／DDL `PRIMARY KEY({",".join(mpk)})` |')
    A('')
    A('同 1.3：原文无索引 sheet。商品主数据按 `SHOHIN_CD`、`SHOHIN_INDEX`、`JANコード`、'
      '`BRAND`/`ITEM`/`MAKER` 等多路检索，但表定义书没有记录任何二级索引。')
    A('')

    A('### 2.4 约束与外键')
    A('')
    mgens = [r for r in m_rows if r['gen']]
    mnns = [r['phys'] for r in m_rows if r['nn']]
    mdflt = [r for r in m_rows if r['dflt']]
    A('| 约束种类 | 数量 | 明细（证据字段名） |')
    A('|---|---:|---|')
    A(f'| 主键（PRIMARY KEY） | {len(mpk)} 列 | {", ".join("`" + p + "`" for p in mpk)}（P 列○） |')
    A(f'| NOT NULL | {len(mnns)} 列 | {", ".join("`" + p + "`" for p in mnns)}（J 列○） |')
    A(f'| 默认值（DEFAULT） | {len(mdflt)} 列 | 全部为 `0`：'
      f'{", ".join("`" + r["phys"] + "`" for r in mdflt)}（Q 列） |')
    A(f'| 汎用マスタ（代码表参照） | {len(mgens)} 列 | '
      f'{", ".join("`" + r["phys"] + "`→" + r["gen"] for r in mgens)}（R 列） |')
    A('| 物理外键（FOREIGN KEY） | 0 | 参照先テーブル列（T 列）仅 1 行有值：No.1 `SHOHIN_CD` → '
      '`HAN07M003SHOHIN`，指向 **Apparebo 侧**另一套库的表与列（U 列 `HANM003001`），不是本库的外键；'
      'DDL 无任何 `FOREIGN KEY` |')
    A('')
    A('另外 AA 列「削除不可」标 〇 的行（`SHOHIN_CD` 及其后大量字段）表示业务上不可删除，'
      '这只是文档层约定，DDL 里没有对应约束。')
    A('')

    A('### 2.5 更新来源')
    A('')
    A('同样，表定义书无「更新元」栏。从规格书检索到含 `M0010_SHOHIN` 的程序中，明确以登録/更新为目的的有：')
    A('')
    for line in [
        '- ★ `1.マスタ\\【GMT100010M70】画面処理仕様書_ＥＣサイト情報登録画面.xlsx` — EC 站点信息登録（写 EC 扩展列）',
        '- ★ `1.マスタ\\【GMT100020M10】画面処理仕様書_商品情報一括アップロード.xlsx` — 商品信息批量上传（全列 INSERT/UPDATE）',
        '- ★ `1.マスタ\\【BMT100020B10】バッチ処理仕様書_商品情報一括アップロード廃止.xlsx` — 批处理（上传处理的废止版）',
        '- `1.マスタ\\【GMT100030M10】画面処理仕様書_商品情報一覧.xlsx`、'
        '`【GMT100080M10】画面処理仕様書_セット商品マスタ一覧照会.xlsx`、'
        '`【GMT100090M10】画面処理仕様書_詰合せ商品構成マスタ一覧照会.xlsx` — 一览・照会，主要只读',
        '- `1.マスタ\\【GMT100040M10】画面処理仕様書_商品構成履歴.xlsx`、'
        '`【GMT100050M10】画面処理仕様書_部材構成履歴.xlsx` — 履历画面，只读',
        '- `1.マスタ\\【BMT100110B10】バッチ処理仕様書_マスタ送信（F→WMS）：商品マスタ.xlsx` — 批处理，读出后送出 WMS',
        '- `3.発注・入荷\\【GOR100010M10】発注入力`、`【GOR100060M10】本館入荷入力`、'
        '`【GOR100090M10】仕入・預り入品伝票処理`、`【GOR100100M10】支給伝票処理`、'
        '`【GOR100200M10】値札発行受付` — 业务画面，取商品名称/单价',
        '- `2.食品生産・物流\\【GPC100010M10】〜【GPC100070M10】`、`【TPC100080R010】`、`【TPC100090R010】` — 食品生产/物流系，以取用为主',
        '- `0.共通部品\\【GCO100010M00】`、`【GCO200030M00】`、`【GCO200040M00】` — 共通检索，只读',
    ]:
        A(line)
    A('')

    # ------------------------------------------------------------ 3
    A('## 3. DDL 对照')
    A('')
    A('DDL 原文位于 `テーブル定義書\\DDL\\` 下（事务表在其子目录 `トランザクション\\`）。'
      '下面**原样贴出** CREATE TABLE 语句，仅在行尾追加 `-- 中文名` 对照注释；'
      '类型、位数、NOT NULL、DEFAULT 一个字未改。')
    A('')
    A('### 3.1 `DDL\\トランザクション\\T2010_HATCHU_HEADER.sql`')
    A('')
    A('```sql')
    for ln in annotate_ddl(sql_t, name2zh):
        A(ln)
    A('```')
    A('')
    A(f'**对照结论**：sheet 有 {len(t_rows)} 个字段行，DDL 只有 {len(dt)} 列，差 {len(t_rows) - len(dt)} 列。'
      f'原 sheet 中带「削除」备注、但 DDL 已剔除的字段：{", ".join("`" + p + "`" for p in t_doc_only)}。'
      '即表定义书的字段表**含历史痕迹**，DDL 是**当前有效态**，两者须对照使用。')
    A('')
    A('### 3.2 `DDL\\M0010_SHOHIN.sql`')
    A('')
    A('```sql')
    for ln in annotate_ddl(sql_m, name2zh):
        A(ln)
    A('```')
    A('')
    A(f'**对照结论**：sheet 有 {len(m_rows)} 行、其中 {len(m_phys)} 行有物理名'
      '（另有 2 组物理名重复：`ARRIVAL_INPUT`（No.417/459）、`SHIPPING_INPUT`（No.419/460）），'
      f'DDL 只有 {len(dm)} 列，差 {len(m_phys) - len(dm)} 列。'
      f'DDL 里没有的物理名共 {len(m_doc_only)} 个，集中在 EC 站点扩展段与后期追加字段'
      '（如 `CATCHCOPY`、`CONTENT`、`TATE_SHOHIN`/`YOKO_SHOHIN`/`TAKASA_SHOHIN`、`SHOHIN_WEIGHT`、'
      '`KENPIN＿RANK`、`KENPIN＿HOW` 等）。'
      '另外 `KENPIN＿RANK`/`KENPIN＿HOW` 用的是**全角下划线**，与 DDL 命名规范不符，属原文录入缺陷。')
    A('')

    # ------------------------------------------------------------ 4
    A('## 4. 从表定义书能直接生成什么')
    A('')
    A('逐条给出「能／不能」及证据字段名。')
    A('')
    A('| # | 产出物 | 结论 | 证据 / 原因 |')
    A('|---|---|---|---|')
    A('| 1 | Entity / DTO | **部分能** | 有物理名+类型即可映射（T2010 57/57 行；M0010 仅 402/486 行）。'
      'M0010 No.271 `凍結シーズン`、No.319 `カラー枝番号`、No.293 `販売開始日時` 等 '
      f'{len(m_rows) - len(m_phys)} 行**没有物理名与类型**，无法生成属性；'
      '且 `ARRIVAL_INPUT`/`SHIPPING_INPUT` 各出现两次，直接生成会**属性重名编译失败**。 |')
    A('| 2 | 校验（Validation） | **只能生成约三成** | 可生成：NOT NULL（T2010 7 列 `DELETE_KBN`〜`SYS_UPDATE_DATE`；'
      'M0010 11 列）、类型与位数（`char(8)`→长度 8）、主键唯一性（`HATCHU_NO`+`RIREKI_NO`）。'
      '**不能生成**：取值范围、正则、业务规则——原文**没有**「最小値/最大値/チェック式/値域」列，'
      '唯一线索是汎用マスタ代码（`WK001`/`NF001`/`SK004`），而代码清单在另一文件 `M0800_HANYO` 里。 |')
    A('| 3 | CRUD（Repository/API） | **不能完整生成** | 单表 CRUD 可由「物理名+主键+NOT NULL+默认值」生成，但：'
      '①无 `created_at`/`updated_at` 的自动更新语义（只有 `SYS_UPDATE_DATE` 等 4 个 `SYS_*` 列，且无触发器定义）；'
      '②无乐观锁列（`VERSION`/`UPDATE_CNT`）；③删除语义不明——`ALIVE_FLG`、`TORIKESHI_FLG`、`DELETE_KBN` '
      '三个标志同时存在，原文未说明优先级。 |')
    A('| 4 | 表关联 / JOIN | **不能生成** | 参照制約 K/L/M（T2010）与 S/T/U（M0010）**全空**；'
      'M0010 唯一有值的 No.1 `SHOHIN_CD → HAN07M003SHOHIN.HANM003001` 指向 Apparebo 侧库，非本库外键。'
      '子表 `T2015_HATCHU_MEISAI` 与 `T2010_HATCHU_HEADER` 的父子关系只能靠命名习惯（`HATCHU_NO`）猜。 |')
    A('| 5 | 索引 / 分表 / 归档策略 | **不能生成** | 无索引 sheet、无二级索引、无「件数」「保存期間」「パーティション」栏；'
      'DDL 亦只有 PRIMARY KEY（T2010 `HATCHU_NO+RIREKI_NO`、M0010 `SHOHIN_CD`），'
      '而业务检索明显会用到 `HATCHUBI`、`SHIIRE_CD`、`SHOHIN_INDEX`、`JANコード`。 |')
    A('| 6 | 更新来源 / 权限矩阵 | **不能生成** | 表定义书无「更新元プログラム」栏；规格书侧「入出力テーブル・ファイル」'
      '清单不区分参照/更新（`【GOR100030M10】発注承認` 与 `【TOR100120R10】注文書PDF作成` 同样只写表名），'
      '无法判定「哪个画面写哪一列」。 |')
    A('| 7 | 单一可信源 | **不能，需先对账** | 表定义书与 DDL 字段数不一致：'
      f'T2010 {len(t_rows)} vs {len(dt)}（8 个已删字段残留）、M0010 {len(m_phys)} vs {len(dm)}'
      f'（{len(m_doc_only)} 个扩展字段未进 DDL）。生成代码前必须先确定以哪一方为准。 |')
    A('')
    A('**总体判断**：表定义书足以生成「数据形状」（POJO 骨架 + 长度/NOT NULL 校验 + 主键），'
      '不足以生成「业务行为」（关联、校验规则、更新边界、索引）。'
      '要补齐这 5 类缺失，需 ①汎用マスタ的代码清单（`M0800_HANYO` 数据）②画面仕様書的列级更新矩阵 '
      '③索引设计书 ④数据量预估表 ⑤触发器/共通部品的更新时间戳约定。')
    A('')

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8') as f:
        f.write('\n'.join(md))

    print('written:', OUT)
    print('T2010 rows:', len(t_rows), 'DDL:', len(dt), 'doc-only:', len(t_doc_only))
    print('M0010 rows:', len(m_rows), 'phys:', len(m_phys), 'DDL:', len(dm), 'doc-only:', len(m_doc_only))
    print('md lines:', len(md))


if __name__ == '__main__':
    main()
