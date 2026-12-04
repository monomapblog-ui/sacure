#!/usr/bin/env python3
"""
アルファロッカーシステム向け産業廃棄物契約書修正
35fda9ec (収集運搬) + e3bd3474 (処分) を修正して出力
"""
import zipfile, shutil, os

SCRATCHPAD = "/tmp/claude-0/-home-user-sacure/1db07409-6d1e-5d98-92a7-465fca194ddc/scratchpad"
OUTPUT_DIR = "/home/user/sacure"

def save_docx(src_path, dst_path, replacements):
    shutil.copy2(src_path, dst_path)
    with zipfile.ZipFile(dst_path, 'r') as z:
        xml = z.read('word/document.xml').decode('utf-8')

    for old, new in replacements:
        if old in xml:
            xml = xml.replace(old, new, 1)
        else:
            print(f"  [WARN] 未発見: {old[:80]!r}")

    tmp = dst_path + '.tmp'
    with zipfile.ZipFile(dst_path, 'r') as zin:
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == 'word/document.xml':
                    zout.writestr(item, xml.encode('utf-8'))
                else:
                    zout.writestr(item, zin.read(item.filename))
    os.replace(tmp, dst_path)
    print(f"保存: {dst_path}")

BR = '<w:r><w:br/></w:r>'

# ===================================================================
# 35fda9ec: 産業廃棄物収集運搬委託契約書
# フォント: ＭＳ 明朝 (東西南北でattribute順が異なる)
# ===================================================================
def fix_unshu():
    src = f"{SCRATCHPAD}/35fda9ec-________________________.docx"
    dst = f"{OUTPUT_DIR}/アルファロッカー_産廃収集運搬委託契約書_261204.docx"

    # 収集運搬委託のランスタイルプレフィックス (共通部)
    R1 = '<w:r><w:rPr><w:rFonts w:eastAsia="ＭＳ 明朝;MS Mincho" w:cs="ＭＳ 明朝;MS Mincho" w:ascii="ＭＳ 明朝;MS Mincho" w:hAnsi="ＭＳ 明朝;MS Mincho"/></w:rPr>'
    R2 = '<w:r><w:rPr><w:rFonts w:ascii="ＭＳ 明朝;MS Mincho" w:hAnsi="ＭＳ 明朝;MS Mincho" w:cs="ＭＳ 明朝;MS Mincho" w:eastAsia="ＭＳ 明朝;MS Mincho"/></w:rPr>'

    replacements = []

    # 1) 契約日: 2026年2月1日 → 2026年12月4日
    # 収集運搬のXML: 末尾が <w:t>日</w:t></w:r></w:p>
    old_date = (
        R1 + '<w:t>2</w:t></w:r>'
        + R2 + '<w:t>月</w:t></w:r>'
        + R1 + '<w:t>1</w:t></w:r>'
        + R2 + '<w:t>日</w:t></w:r></w:p>'
    )
    new_date = (
        R1 + '<w:t>12</w:t></w:r>'
        + R2 + '<w:t>月</w:t></w:r>'
        + R1 + '<w:t>4</w:t></w:r>'
        + R2 + '<w:t>日</w:t></w:r></w:p>'
    )
    replacements.append((old_date, new_date))

    # 2) 甲欄: 空白 → 株式会社アルファロッカーシステム
    replacements.append((
        '<w:t>　　　　　　　　　　　　　　</w:t>',
        '<w:t>株式会社アルファロッカーシステム</w:t>'
    ))

    # 3) 排出事業所名称: 大東建託→3拠点
    RSMALL = '<w:r><w:rPr><w:rFonts w:ascii="ＭＳ 明朝;MS Mincho" w:hAnsi="ＭＳ 明朝;MS Mincho" w:cs="ＭＳ Ｐゴシック" w:eastAsia="ＭＳ 明朝;MS Mincho"/><w:kern w:val="0"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>'
    replacements.append((
        RSMALL + '<w:t>大東建託　鵜の木　産後ケア施設</w:t></w:r></w:p></w:tc>',
        RSMALL + '<w:t>①牛込柳町倉庫</w:t></w:r>'
        + BR
        + RSMALL + '<w:t>②新宿事務所（永谷ビル3F）</w:t></w:r>'
        + BR
        + RSMALL + '<w:t>③横浜分室</w:t></w:r></w:p></w:tc>'
    ))

    # 4) 排出事業所所在地: 大田区鵜の木1-23-15 → 3拠点
    RADDR = '<w:r><w:rPr><w:rFonts w:ascii="ＭＳ 明朝;MS Mincho" w:hAnsi="ＭＳ 明朝;MS Mincho" w:cs="ＭＳ 明朝;MS Mincho"/></w:rPr>'
    RADDR2 = '<w:r><w:rPr><w:rFonts w:cs="ＭＳ 明朝;MS Mincho" w:ascii="ＭＳ 明朝;MS Mincho" w:hAnsi="ＭＳ 明朝;MS Mincho"/></w:rPr>'
    replacements.append((
        RADDR + '<w:t>大田区鵜の木</w:t></w:r>' + RADDR2 + '<w:t>1-23-15</w:t></w:r>',
        RADDR + '<w:t>①新宿区市谷柳町11</w:t></w:r>'
        + BR
        + RADDR + '<w:t>②新宿区歌舞伎町2-45-5</w:t></w:r>'
        + BR
        + RADDR + '<w:t>③横浜市中区長者町5丁目48番地</w:t></w:r>'
    ))

    # 5) 廃棄物の種類 (3行→1行)
    replacements.append(('<w:t>廃プラスチック類、金属くず、</w:t>', '<w:t>遺失物（普通ごみ、厨芥類、紙屑類等）</w:t>'))
    replacements.append(('<w:t>ガラスくず、コンクリートくず、</w:t>', '<w:t></w:t>'))
    replacements.append(('<w:t>陶磁器くず</w:t>', '<w:t></w:t>'))

    # 6) 予定数量セル: 15袋/月 → スポット（都度）
    # R1(eastAsia-first)+R2(ascii-first)で一括置換して第15条を誤置換しない
    old_yotei = (
        R1 + '<w:t>15</w:t></w:r>'
        + R2 + '<w:t>袋</w:t></w:r>'
        + R1 + '<w:t>/</w:t></w:r>'
        + R2 + '<w:t>月</w:t></w:r>'
    )
    new_yotei = R1 + '<w:t>スポット（都度）</w:t></w:r>'
    replacements.append((old_yotei, new_yotei))

    # 7) 単価セル: 運搬費 150円/袋 → 収集運搬費 60,000円/回
    old_tanka = (
        R2 + '<w:t xml:space="preserve">運搬費 </w:t></w:r>'
        + R1 + '<w:t>150</w:t></w:r>'
        + R2 + '<w:t>円</w:t></w:r>'
        + R1 + '<w:t>/</w:t></w:r>'
        + R2 + '<w:t>袋</w:t></w:r>'
    )
    new_tanka = R2 + '<w:t>収集運搬費　60,000円/回（税別）</w:t></w:r>'
    replacements.append((old_tanka, new_tanka))
    # 8) 有効期間開始: 2026年2月1日から → 2026年12月1日から
    old_start = (
        R1 + '<w:t>2</w:t></w:r>'
        + R2 + '<w:t>月</w:t></w:r>'
        + R1 + '<w:t>1</w:t></w:r>'
        + R2 + '<w:t>日　から　</w:t></w:r>'
    )
    new_start = (
        R1 + '<w:t>12</w:t></w:r>'
        + R2 + '<w:t>月</w:t></w:r>'
        + R1 + '<w:t>1</w:t></w:r>'
        + R2 + '<w:t>日　から　</w:t></w:r>'
    )
    replacements.append((old_start, new_start))

    # 9) 有効期間終了: 2027年1月31日まで → 2027年11月30日まで
    old_end = (
        R1 + '<w:t>1</w:t></w:r>'
        + R2 + '<w:t>月</w:t></w:r>'
        + R1 + '<w:t>31</w:t></w:r>'
        + R2 + '<w:t>日　まで</w:t></w:r>'
    )
    new_end = (
        R1 + '<w:t>11</w:t></w:r>'
        + R2 + '<w:t>月</w:t></w:r>'
        + R1 + '<w:t>30</w:t></w:r>'
        + R2 + '<w:t>日　まで</w:t></w:r>'
    )
    replacements.append((old_end, new_end))

    # 10) 荷姿「袋」が最後に残っていれば → 袋のまま（OK）

    save_docx(src, dst, replacements)


# ===================================================================
# e3bd3474: 産業廃棄物処分委託契約書
# フォント: 空の <w:rPr></w:rPr>
# ===================================================================
def fix_shobun():
    src = f"{SCRATCHPAD}/e3bd3474-________________________.docx"
    dst = f"{OUTPUT_DIR}/アルファロッカー_産廃処分委託契約書_261204.docx"

    R0 = '<w:r><w:rPr></w:rPr>'

    replacements = []

    # 1) 契約日: 2026年2月1日 → 2026年12月4日
    # e3bd3474 の XML: 末尾が <w:t>日</w:t></w:r></w:p>
    old_date = (
        R0 + '<w:t>2</w:t></w:r>'
        + R0 + '<w:t>月　</w:t></w:r>'
        + R0 + '<w:t>1</w:t></w:r>'
        + R0 + '<w:t>日</w:t></w:r></w:p>'
    )
    new_date = (
        R0 + '<w:t>12</w:t></w:r>'
        + R0 + '<w:t>月　</w:t></w:r>'
        + R0 + '<w:t>4</w:t></w:r>'
        + R0 + '<w:t>日</w:t></w:r></w:p>'
    )
    replacements.append((old_date, new_date))

    # 2) 甲欄: 最初の空白行 → 株式会社アルファロッカーシステム
    replacements.append((
        '<w:t xml:space="preserve">　　　　　　　　　　　　　　 </w:t>',
        '<w:t>株式会社アルファロッカーシステム</w:t>'
    ))

    # 3) 排出事業所名称
    RSMALL = '<w:r><w:rPr><w:rFonts w:ascii="ＭＳ 明朝;MS Mincho" w:hAnsi="ＭＳ 明朝;MS Mincho" w:cs="ＭＳ Ｐゴシック" w:eastAsia="ＭＳ 明朝;MS Mincho"/><w:kern w:val="0"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>'
    replacements.append((
        RSMALL + '<w:t>大東建託　鵜の木　産後ケア施設</w:t></w:r></w:p></w:tc>',
        RSMALL + '<w:t>①牛込柳町倉庫</w:t></w:r>'
        + BR
        + RSMALL + '<w:t>②新宿事務所（永谷ビル3F）</w:t></w:r>'
        + BR
        + RSMALL + '<w:t>③横浜分室</w:t></w:r></w:p></w:tc>'
    ))

    # 4) 排出事業所所在地
    RADDR = '<w:r><w:rPr><w:rFonts w:ascii="ＭＳ 明朝;MS Mincho" w:hAnsi="ＭＳ 明朝;MS Mincho" w:cs="ＭＳ 明朝;MS Mincho"/></w:rPr>'
    RADDR2 = '<w:r><w:rPr><w:rFonts w:cs="ＭＳ 明朝;MS Mincho" w:ascii="ＭＳ 明朝;MS Mincho" w:hAnsi="ＭＳ 明朝;MS Mincho"/></w:rPr>'
    replacements.append((
        RADDR + '<w:t>大田区鵜の木</w:t></w:r>' + RADDR2 + '<w:t>1-23-15</w:t></w:r>',
        RADDR + '<w:t>①新宿区市谷柳町11</w:t></w:r>'
        + BR
        + RADDR + '<w:t>②新宿区歌舞伎町2-45-5</w:t></w:r>'
        + BR
        + RADDR + '<w:t>③横浜市中区長者町5丁目48番地</w:t></w:r>'
    ))

    # 5) 廃棄物の種類
    replacements.append(('<w:t>廃プラスチック類、金属くず、ガラスくず、</w:t>', '<w:t>遺失物（普通ごみ、厨芥類、紙屑類等）</w:t>'))
    replacements.append(('<w:t>コンクリートくず、陶磁器くず</w:t>', '<w:t></w:t>'))

    # 6) 予定数量セル: 約15/袋 → スポット（都度）（一括置換で第15条を誤置換しない）
    old_shobun_yotei = (
        '<w:r><w:rPr></w:rPr><w:t>約</w:t></w:r>'
        + '<w:r><w:rPr></w:rPr><w:t>15</w:t></w:r>'
        + '<w:r><w:rPr></w:rPr><w:t>/</w:t></w:r>'
        + '<w:r><w:rPr></w:rPr><w:t>袋</w:t></w:r>'
    )
    new_shobun_yotei = '<w:r><w:rPr></w:rPr><w:t>スポット（都度）</w:t></w:r>'
    replacements.append((old_shobun_yotei, new_shobun_yotei))

    # 7) 単価: 処分費：350円/袋 → 見積書に基づく各拠点の処分費
    replacements.append((R0 + '<w:t>処分</w:t></w:r>' + R0 + '<w:t>費　</w:t></w:r>' + R0 + '<w:t>：　</w:t></w:r>' + R0 + '<w:t>350</w:t></w:r>' + R0 + '<w:t>円</w:t></w:r>' + R0 + '<w:t>/</w:t></w:r>' + R0 + '<w:t>袋</w:t></w:r>',
        R0 + '<w:t>①38,000円/回（牛込柳町）</w:t></w:r>'
        + BR
        + R0 + '<w:t>②③23,000円/回（新宿・横浜）</w:t></w:r>'
    ))

    # 8) 有効期間開始: 2026年2月1日から → 2026年12月1日から
    old_start = (
        R0 + '<w:t>2</w:t></w:r>'
        + R0 + '<w:t>月　</w:t></w:r>'
        + R0 + '<w:t>1</w:t></w:r>'
        + R0 + '<w:t>日　から　</w:t></w:r>'
    )
    new_start = (
        R0 + '<w:t>12</w:t></w:r>'
        + R0 + '<w:t>月　</w:t></w:r>'
        + R0 + '<w:t>1</w:t></w:r>'
        + R0 + '<w:t>日　から　</w:t></w:r>'
    )
    replacements.append((old_start, new_start))

    # 9) 有効期間終了: 2027年1月31日まで → 2027年11月30日まで
    old_end = (
        R0 + '<w:t>1</w:t></w:r>'
        + R0 + '<w:t>月　</w:t></w:r>'
        + R0 + '<w:t>31</w:t></w:r>'
        + R0 + '<w:t>日　まで</w:t></w:r>'
    )
    new_end = (
        R0 + '<w:t>11</w:t></w:r>'
        + R0 + '<w:t>月　</w:t></w:r>'
        + R0 + '<w:t>30</w:t></w:r>'
        + R0 + '<w:t>日　まで</w:t></w:r>'
    )
    replacements.append((old_end, new_end))

    save_docx(src, dst, replacements)


def fix_ippai():
    src = "/root/.claude/uploads/1db07409-6d1e-5d98-92a7-465fca194ddc/870a39fc-_________________.doc"
    dst = f"{OUTPUT_DIR}/アルファロッカー_一廃収集運搬処理委託契約書_261204.docx"

    # まず.docを.docxに変換
    import subprocess, tempfile, shutil
    tmp_docx = "/tmp/870a39fc-_________________.docx"
    if not __import__('os').path.exists(tmp_docx):
        result = subprocess.run(
            ['soffice', '--headless', '--convert-to', 'docx', '--outdir', '/tmp', src],
            capture_output=True, text=True
        )
        print(result.stdout)
        if result.returncode != 0:
            print(result.stderr)
            return

    # フォント変数
    HG_EE = ('<w:r><w:rPr><w:rFonts w:eastAsia="HG創英角ｺﾞｼｯｸUB"'
             ' w:cs="HG創英角ｺﾞｼｯｸUB"'
             ' w:ascii="HG創英角ｺﾞｼｯｸUB"'
             ' w:hAnsi="HG創英角ｺﾞｼｯｸUB"/>'
             '<w:color w:val="EE0000"/></w:rPr>')
    HG_FF = ('<w:r><w:rPr><w:rFonts w:eastAsia="HG創英角ｺﾞｼｯｸUB"'
             ' w:cs="HG創英角ｺﾞｼｯｸUB"'
             ' w:ascii="HG創英角ｺﾞｼｯｸUB"'
             ' w:hAnsi="HG創英角ｺﾞｼｯｸUB"/>'
             '<w:color w:val="FF0000"/></w:rPr>')
    HG_FF2 = ('<w:r><w:rPr><w:rFonts w:ascii="HG創英角ｺﾞｼｯｸUB"'
              ' w:hAnsi="HG創英角ｺﾞｼｯｸUB"'
              ' w:cs="HG創英角ｺﾞｼｯｸUB"'
              ' w:eastAsia="HG創英角ｺﾞｼｯｸUB"/>'
              '<w:color w:val="FF0000"/></w:rPr>')
    HG_EE_SZ = ('<w:r><w:rPr><w:rFonts w:eastAsia="HG創英角ｺﾞｼｯｸUB"'
                ' w:cs="HG創英角ｺﾞｼｯｸUB"'
                ' w:ascii="HG創英角ｺﾞｼｯｸUB"'
                ' w:hAnsi="HG創英角ｺﾞｼｯｸUB"/>'
                '<w:color w:val="EE0000"/><w:szCs w:val="21"/></w:rPr>')
    MS_SZ = ('<w:r><w:rPr><w:rFonts w:ascii="ＭＳ 明朝;MS Mincho"'
             ' w:hAnsi="ＭＳ 明朝;MS Mincho"'
             ' w:cs="ＭＳ 明朝;MS Mincho"/>'
             '<w:szCs w:val="21"/></w:rPr>')
    # MS_CS: cs-first (kg/, /kg)
    MS_CS = '<w:r><w:rPr><w:rFonts w:cs="ＭＳ 明朝;MS Mincho" w:ascii="ＭＳ 明朝;MS Mincho" w:hAnsi="ＭＳ 明朝;MS Mincho"/></w:rPr>'
    # MS: ascii-first (月, 円, （税別）)
    MS = '<w:r><w:rPr><w:rFonts w:ascii="ＭＳ 明朝;MS Mincho" w:hAnsi="ＭＳ 明朝;MS Mincho" w:cs="ＭＳ 明朝;MS Mincho"/></w:rPr>'
    R0 = '<w:r><w:rPr></w:rPr>'

    replacements = []

    # 1) 契約日: 2026年4月1日 → 2026年12月4日（EE0000+R0パターン）
    old_date = (HG_EE + '<w:t>2026</w:t></w:r>' + R0 + '<w:t>年　</w:t></w:r>'
                + HG_EE + '<w:t>4</w:t></w:r>' + R0 + '<w:t>月　</w:t></w:r>'
                + HG_EE + '<w:t>1</w:t></w:r>' + R0 + '<w:t>日</w:t></w:r>')
    new_date = (HG_EE + '<w:t>2026</w:t></w:r>' + R0 + '<w:t>年　</w:t></w:r>'
                + HG_EE + '<w:t>12</w:t></w:r>' + R0 + '<w:t>月　</w:t></w:r>'
                + HG_EE + '<w:t>4</w:t></w:r>' + R0 + '<w:t>日</w:t></w:r>')
    replacements.append((old_date, new_date))

    # 2) 甲の店名: 株式会社〇〇〇 → 株式会社アルファロッカーシステム（HG_FF2 ascii first）
    replacements.append((
        HG_FF2 + '<w:t>株式会社〇〇〇</w:t></w:r>',
        HG_FF2 + '<w:t>株式会社アルファロッカーシステム</w:t></w:r>'
    ))

    # 3) 甲の所在地: 東京都〇〇区〇〇 〇-〇〇-〇 → 3拠点
    old_addr = (HG_FF2 + '<w:t>東京都〇〇区〇〇 〇</w:t></w:r>'
                + HG_FF + '<w:t>-</w:t></w:r>'
                + HG_FF2 + '<w:t>〇〇</w:t></w:r>'
                + HG_FF + '<w:t>-</w:t></w:r>'
                + HG_FF2 + '<w:t>〇</w:t></w:r>')
    new_addr = (HG_FF2 + '<w:t>①新宿区市谷柳町11</w:t></w:r>'
                + BR
                + HG_FF2 + '<w:t>②新宿区歌舞伎町2-45-5</w:t></w:r>'
                + BR
                + HG_FF2 + '<w:t>③横浜市中区長者町5丁目48番地</w:t></w:r>')
    replacements.append((old_addr, new_addr))

    # 4) 予定数量: 1000 kg/月 → スポット（都度）
    old_yotei = (HG_FF + '<w:t>1000</w:t></w:r>'
                 + MS_CS + '<w:t>kg/</w:t></w:r>'
                 + MS + '<w:t>月</w:t></w:r>')
    new_yotei = HG_FF + '<w:t>スポット（都度）</w:t></w:r>'
    replacements.append((old_yotei, new_yotei))

    # 5) 単価: 40円/kg（税別） → 60,000円/回（税別）
    old_tanka = (HG_FF + '<w:t>40</w:t></w:r>'
                 + MS + '<w:t>円</w:t></w:r>'
                 + MS_CS + '<w:t>/kg</w:t></w:r>'
                 + MS + '<w:t>　（税別）</w:t></w:r>')
    new_tanka = (HG_FF + '<w:t>60,000円/回</w:t></w:r>'
                 + MS + '<w:t>　（税別）</w:t></w:r>')
    replacements.append((old_tanka, new_tanka))

    # 6) 有効期間開始: 2026年4月1日 → 2026年12月1日（szCsバリアント、20+26分割、日は全角１）
    # ascii-first HG (EE0000+szCs) の変数
    HG_EE_SZ2 = ('<w:r><w:rPr><w:rFonts w:ascii="HG創英角ｺﾞｼｯｸUB"'
                 ' w:hAnsi="HG創英角ｺﾞｼｯｸUB"'
                 ' w:cs="HG創英角ｺﾞｼｯｸUB"'
                 ' w:eastAsia="HG創英角ｺﾞｼｯｸUB"/>'
                 '<w:color w:val="EE0000"/><w:szCs w:val="21"/></w:rPr>')
    old_start = (HG_EE_SZ + '<w:t>20</w:t></w:r>' + HG_EE_SZ + '<w:t>26</w:t></w:r>'
                 + MS_SZ + '<w:t>年</w:t></w:r>' + MS_SZ + '<w:t>　</w:t></w:r>'
                 + HG_EE_SZ + '<w:t>4</w:t></w:r>'
                 + MS_SZ + '<w:t>月</w:t></w:r>' + MS_SZ + '<w:t>　</w:t></w:r>'
                 + HG_EE_SZ2 + '<w:t>１</w:t></w:r>'
                 + MS_SZ + '<w:t>日</w:t></w:r>')
    new_start = (HG_EE_SZ + '<w:t>20</w:t></w:r>' + HG_EE_SZ + '<w:t>26</w:t></w:r>'
                 + MS_SZ + '<w:t>年</w:t></w:r>' + MS_SZ + '<w:t>　</w:t></w:r>'
                 + HG_EE_SZ + '<w:t>12</w:t></w:r>'
                 + MS_SZ + '<w:t>月</w:t></w:r>' + MS_SZ + '<w:t>　</w:t></w:r>'
                 + HG_EE_SZ2 + '<w:t>１</w:t></w:r>'
                 + MS_SZ + '<w:t>日</w:t></w:r>')
    replacements.append((old_start, new_start))

    # 7) 有効期間終了: 2027年3月31日 → 2027年11月30日（szCsバリアント）
    old_end = (HG_EE_SZ + '<w:t>2027</w:t></w:r>'
               + MS_SZ + '<w:t>年　</w:t></w:r>'
               + HG_EE_SZ + '<w:t>3</w:t></w:r>'
               + MS_SZ + '<w:t>月　</w:t></w:r>'
               + HG_EE_SZ + '<w:t>31</w:t></w:r>'
               + MS_SZ + '<w:t>日　まで</w:t></w:r>')
    new_end = (HG_EE_SZ + '<w:t>2027</w:t></w:r>'
               + MS_SZ + '<w:t>年　</w:t></w:r>'
               + HG_EE_SZ + '<w:t>11</w:t></w:r>'
               + MS_SZ + '<w:t>月　</w:t></w:r>'
               + HG_EE_SZ + '<w:t>30</w:t></w:r>'
               + MS_SZ + '<w:t>日　まで</w:t></w:r>')
    replacements.append((old_end, new_end))

    save_docx(tmp_docx, dst, replacements)


if __name__ == '__main__':
    print("=== 産業廃棄物収集運搬委託契約書 ===")
    fix_unshu()
    print("\n=== 産業廃棄物処分委託契約書 ===")
    fix_shobun()
    print("\n=== 一般廃棄物収集運搬処理委託契約書 ===")
    fix_ippai()
    print("\n完了")
