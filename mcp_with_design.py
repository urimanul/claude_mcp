import os
import sys

# FastMCP内部のRichHandler（logging）によるエラーを回避
os.environ["FASTMCP_LOGGING"] = "none"

try:
    from fastmcp import FastMCP
    import psycopg2
    from pgvector.psycopg2 import register_vector
    import google.generativeai as genai
    from pptx import Presentation
    # 追加のインポート
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.oxml import parse_xml # 箇条書きアイコン変更用
except ImportError as e:
    # 起動エラーをstderrに出力（MCP通信を汚染しない）
    print(f"Error: Missing library {e}. Run: pip install fastmcp psycopg2-binary pgvector python-pptx google-generativeai", file=sys.stderr)
    sys.exit(1)

# --- 設定 ---
GEMINI_API_KEY = "AIzaSyASIUGOaPR5Y2LnfkjMlXTRXQCVJAhY7w0"
'''DB_CONFIG = {
    "host": "www.ryhintl.com",
    "dbname": "smair",
    "user": "smairuser",
    "password": "smairuser",
    "port": "10629"
}'''

DB_CONFIG = {
    "host": "ring-llc.com",
    "dbname": "smair",
    "user": "smairuser",
    "password": "smairuser",
    "port": "36001"
}

# ロゴ画像のパス（Documentsフォルダ内）
LOGO_PATH = os.path.expanduser("~/Documents/RYHLOGO.png")

# Geminiの初期化
genai.configure(api_key=GEMINI_API_KEY)
mcp = FastMCP("PPTX-DB-Tool")

def get_embedding(text):
    """
    text-embedding-004 を使用して、DB定義に合わせた 768次元を取得。
    """
    result = genai.embed_content(
        model="models/gemini-embedding-001",
        content=text,
        task_type="retrieval_query",
        output_dimensionality=768  # 768次元に固定
    )
    return result['embedding']

@mcp.tool()
def search_kdb(query: str) -> str:
    """
    claude_ragテーブルから類似情報を検索します。
    """
    conn = None
    try:
        embedding = get_embedding(query)
        
        conn = psycopg2.connect(**DB_CONFIG)
        register_vector(conn)
        cur = conn.cursor()
        
        # 修正: contentのみを取得し、::vector でキャスト
        cur.execute(
            "SELECT content FROM documents ORDER BY embedding <=> %s::vector LIMIT 5",
            (embedding,)
        )
        rows = cur.fetchall()
        cur.close()
        
        if not rows:
            return "データベース内に該当する情報は見つかりませんでした。"
            
        results = []
        for r in rows:
            # カラムが一つ(content)なので index 0 を使用
            content = r[0] if r[0] else "(内容なし)"
            results.append(f"【検索結果】\n{content}")
            
        return "\n---\n".join(results)
    
    except Exception as e:
        # エラーは文字列としてClaudeに返す
        return f"DBエラーが発生しました: {str(e)}"
    finally:
        if conn:
            conn.close()

# --- 箇条書きアイコン（行頭文字）を変更するためのユーティリティ関数 ---
def set_paragraph_bullet(paragraph, bullet_char):
    """
    パラグラフ（箇条書きの一行）の行頭文字（Bullet）を変更します。
    bullet_char: 'n' (None), 'b' (Block), 'c' (Circle), 'w' (Arrow) などを指定
    """
    # XMLを直接操作して、箇条書きの設定を上書きする
    p_pr = paragraph._p.get_or_add_pPr()
    
    # 既存の箇条書き設定をクリア
    for child in p_pr.getchildren():
        if child.tag.endswith('buAutoNum') or child.tag.endswith('buChar'):
            p_pr.remove(child)
            
    if bullet_char == 'n': # なし
        parse_xml('<a:buNone xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>')
    elif bullet_char == 'b': # 四角 (Block)
        parse_xml('<a:buChar xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" char="■"/>')
    elif bullet_char == 'w': # 矢印 (Arrow)
        parse_xml('<a:buChar xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" char="➡"/>')
    else: # デフォルト (Circle)
        parse_xml('<a:buChar xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" char="●"/>')
    
    # 変更したXML要素を追加
    p_pr.append(parse_xml('<a:buFont xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="Arial"/>')) # フォントも固定

@mcp.tool()
def build_pptx(filename: str, slides: list[dict]):
    """
    ロゴ挿入と箇条書きアイコン変更を実装した、デザイン強化版スライドを作成します。
    """
    try:
        prs = Presentation()
        
        # スライドサイズの微調整 (16:9 ワイドスクリーン設定)
        prs.slide_width = Inches(13.33)
        prs.slide_height = Inches(7.5)

        for s in slides:
            # レイアウト1: タイトルとコンテンツ
            slide_layout = prs.slide_layouts[1]
            slide = prs.slides.add_slide(slide_layout)
            
            # --- 1. 背景色の設定 (ダークテーマ) ---
            background = slide.background
            fill = background.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor(28, 35, 49) # 深い紺色

            # --- 2. ロゴの挿入（右上） ---
            if os.path.exists(LOGO_PATH):
                # ロゴの配置位置（右上）とサイズ
                left = Inches(11.5) # 右端からの距離
                top = Inches(0.2)   # 上端からの距離
                height = Inches(0.8) # 高さを固定（幅は自動調整）
                slide.shapes.add_picture(LOGO_PATH, left, top, height=height)
            else:
                # ロゴが見つからない場合は、stderrに出力（エラーにはしない）
                print(f"Warning: Logo not found at {LOGO_PATH}", file=sys.stderr)

            # --- 3. タイトルの装飾 ---
            title_shape = slide.shapes.title
            title_shape.text = str(s.get('title', 'No Title'))
            
            title_text_frame = title_shape.text_frame
            title_text_frame.word_wrap = True
            for paragraph in title_text_frame.paragraphs:
                paragraph.font.name = 'Meiryo'
                paragraph.font.size = Pt(36)
                paragraph.font.bold = True
                paragraph.font.color.rgb = RGBColor(255, 255, 255) # 白
                paragraph.alignment = PP_ALIGN.LEFT

            # --- 4. 本文（ボディ）の装飾 ---
            body_shape = slide.placeholders[1]
            body_shape.text = str(s.get('body', ''))
            
            body_text_frame = body_shape.text_frame
            body_text_frame.word_wrap = True
            
            # 全体のパラグラフ（箇条書き）をループ処理
            for paragraph in body_text_frame.paragraphs:
                # フォント設定
                paragraph.font.name = 'Meiryo'
                paragraph.font.size = Pt(20)
                paragraph.font.color.rgb = RGBColor(220, 220, 220) # 薄いグレー
                paragraph.space_before = Pt(10)
                
                # --- 5. 箇条書きアイコン（行頭文字）の変更 ---
                # インデント（段落）の深さに応じてアイコンを変える（今回は全て'w'(矢印)に固定）
                set_paragraph_bullet(paragraph, 'w') # 'w'(矢印)に設定。'b'(四角)なども可。

            # --- 6. アクセント線の追加 ---
            # タイトルの下に細いオレンジの線を引く
            left = Inches(0.5)
            top = Inches(1.3)
            width = Inches(10.5) # ロゴを避けて少し短く
            height = Pt(2)
            line = slide.shapes.add_shape(
                1, left, top, width, height # 1は四角形(Rectangle)
            )
            line.fill.solid()
            line.fill.fore_color.rgb = RGBColor(255, 165, 0) # オレンジ
            line.line.visible = False

        if not filename.lower().endswith('.pptx'):
            filename += '.pptx'
            
        # パスを解決して保存
        output_path = os.path.expanduser(f"~/Documents/{filename}")
        prs.save(output_path)
        
        return f"ロゴとカスタムアイコンを適用したスライドを作成しました！ 保存先: {output_path}"
    except Exception as e:
        return f"PPTX作成エラー: {str(e)}"

if __name__ == "__main__":
    mcp.run()