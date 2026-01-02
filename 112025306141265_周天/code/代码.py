import os
import re
import time
import requests
import pypdf
import fitz
import docx
import pandas as pd  #
from docx.shared import Inches, Pt, RGBColor
import matplotlib.pyplot as plt

# 配置区域
CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
BASE_DIR = os.path.dirname(CURRENT_DIR)
# 输入和输出路径
PDF_FOLDER_PATH = os.path.join(BASE_DIR, 'paper')
OUTPUT_FOLDER = os.path.join(BASE_DIR, 'output')
OUTPUT_WORD_PATH = os.path.join(OUTPUT_FOLDER, '文献阅读总结报告.docx')
OUTPUT_EXCEL_PATH = os.path.join(OUTPUT_FOLDER, '文献清单_汇总.xlsx')
if not os.path.exists(OUTPUT_FOLDER):
    os.makedirs(OUTPUT_FOLDER)

# 关键词列表
KEYWORDS = ["Self", "Confidence", "personality"]

# =========================================================
# 获取论文相关数据
def clean_filename_component(text):
    """清理文件名组件"""
    if not text: return ""
    text = re.sub(r'[\\/*?"<>|\[\]()]', '', text)
    text = text.replace('\n', ' ').replace('\r', '').replace(':', ' - ')
    return ' '.join(text.split()).strip()

def get_metadata_by_doi(pdf_path):
    """通过 DOI 获取 CrossRef 元数据"""
    try:
        doc = fitz.open(pdf_path)
        if len(doc) < 1: return None
        text = doc[0].get_text()
        doc.close()

        doi_pattern = r'\b(10\.\d{4,9}/[-._;()/:A-Z0-9]+)\b'
        match = re.search(doi_pattern, text, re.IGNORECASE)

        if not match: return None

        doi = match.group(1)

        url = f"https://api.crossref.org/works/{doi}"
        headers = {'User-Agent': 'ResearchBot/1.0 (mailto:student@example.com)'}

        response = requests.get(url, headers=headers, timeout=5)

        if response.status_code == 200:
            data = response.json()['message']

            title = data.get('title', ['Unknown Title'])[0]
            container = data.get('container-title', [])
            journal_name = container[0] if container else "Unknown Journal"

            published = data.get('published-print') or data.get('published-online')
            year = str(published['date-parts'][0][0]) if published else "0000"

            authors_list = data.get('author', [])
            if authors_list:
                first_author = authors_list[0].get('family', authors_list[0].get('given', 'Unknown'))
            else:
                first_author = "Anon"

            return {
                "title": title, "year": year,
                "author": first_author, "journal": journal_name
            }
    except Exception:
        return None
    return None

def extract_title_fallback(pdf_path):
    """如果没有doi，用字号提取获取标题"""
    try:
        doc = fitz.open(pdf_path)
        if len(doc) == 0: return None
        page = doc[0]
        blocks = page.get_text("dict").get("blocks", [])
        spans = []
        for block in blocks:
            if "lines" in block:
                for line in block["lines"]:
                    for span in line["spans"]:
                        text = span["text"].strip()
                        if text:
                            spans.append({"text": text, "size": span["size"]})

        if not spans: return None
        sizes = sorted(set(span["size"] for span in spans), reverse=True)
        largest_text_spans = [s for s in spans if s["size"] == sizes[0]]
        return " ".join([s["text"] for s in largest_text_spans])
    except:
        return None
    finally:
        if 'doc' in locals(): doc.close()

# =========================================================
# B. 论文类型判断（重命名用），学位论文不进行重命名，因为学位论文没有doi，知网下载的一般就是标题名
def is_chinese_thesis(pdf_path):
    """检测是否为中文硕博论文"""
    try:
        doc = fitz.open(pdf_path)
        text = ""
        for i in range(min(2, len(doc))):
            text += doc[i].get_text()
        doc.close()
        text = text.replace(" ", "")
        thesis_keywords = ["硕士学位论文", "博士学位论文", "硕士论文", "博士论文"]
        for kw in thesis_keywords:
            if kw in text: return True
        return False
    except Exception:
        return False

# =========================================================
# C. PDF 文本处理 & 摘要提取
def extract_abstract_from_text(cleaned: str, max_chars: int = 3500) -> str | None:
    if not cleaned:
        return None
    text = cleaned

    # 1) 起点：优先匹配中文“摘 要/摘要”，再匹配英文 Abstract
    start_patterns = [
        r'摘\s*要',  # 处理“摘 要”被空格断开的情况（心理学报常见）
        r'\b摘要\b',
        r'\bAbstract\b',
    ]

    m = None
    for sp in start_patterns:
        m = re.search(sp, text, re.IGNORECASE)
        if m:
            break
    if not m:
        return None

    tail = text[m.end():].strip()

    # 清掉开头常见符号，比如 "Abstract:" / "摘要："
    tail = re.sub(r'^[\s:：\-–—]+', '', tail)

    # 2) 终点：摘要后常见结构
    end_patterns = [
        r'关键词', r'\bKeywords?\b', r'\bIndex Terms?\b', r'\bKey\s*words?\b',
        # 西语关键词/摘要
        r'\bRESUMEN\b', r'\bResumen\b', r'Palabras\s+clave',
        # 引言/Introduction
        r'\b1\s*[\.\)]\s*Introduction\b', r'\bI\s*[\.\)]\s*Introduction\b', r'\bIntroduction\b',
        r'\b1\s*[\.\)]\s*引言\b', r'\b引言\b',
        # 期刊常见“分类号”等
        r'分类号',
    ]

    end_idx = None
    for ep in end_patterns:
        mm = re.search(ep, tail, re.IGNORECASE)
        if mm:
            end_idx = mm.start()
            break

    abstract = tail if end_idx is None else tail[:end_idx]
    abstract = re.sub(r'\s+', ' ', abstract).strip()

    # 太短就当提取失败，避免把作者/基金信息当摘要
    if len(abstract) < 80:
        return None

    if len(abstract) > max_chars:
        abstract = abstract[:max_chars].rstrip() + "..."

    return abstract

#寻找参考文献起始页
def find_references_start_page(reader, max_scan_pages=200):
    """
    返回参考文献开始页的页码(0-based)；找不到则返回 None
    """
    patterns = [
        r'^\s*references\s*$', r'^\s*bibliography\s*$',
        r'^\s*reference\s*$',
        r'^\s*参考文献\s*$', r'^\s*文献\s*$', r'^\s*引用文献\s*$',
        r'^\s*参考资料\s*$',
    ]

    n = min(len(reader.pages), max_scan_pages)
    for i in range(n):
        text = reader.pages[i].extract_text() or ""
        # 按行检测标题
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        for ln in lines[:60]:  # 只看页面靠前位置，避免正文里提到“references”
            for p in patterns:
                if re.match(p, ln, re.IGNORECASE):
                    return i
        # 有的 PDF 没有换行，直接全文搜一个明显标题
        if re.search(r'\bReferences\b', text, re.IGNORECASE) and re.search(r'^\s*References\s*$',
                                                                          text, re.IGNORECASE | re.MULTILINE):
            return i
        if re.search(r'参考文献', text):
            return i
    return None

#读取时排除参考文献
def read_body_text_excluding_references(file_path, max_scan_pages=200):
    """
    读取全文正文（排除参考文献起始页之后的内容），返回清洗后的字符串
    """
    try:
        reader = pypdf.PdfReader(file_path)
        ref_start = find_references_start_page(reader, max_scan_pages=max_scan_pages)
        end_page = ref_start if ref_start is not None else len(reader.pages)

        chunks = []
        for i in range(end_page):
            t = reader.pages[i].extract_text()
            if t:
                chunks.append(t)
        return re.sub(r'\s+', ' ', "\n".join(chunks)).strip()
    except Exception:
        return ""


# =========================================================
# D. 关键词统计和摘录抽取
def count_keywords_in_text(text: str, keywords):
    counts = {kw: 0 for kw in keywords}
    if not text:
        return counts
    for kw in keywords:
        counts[kw] = len(re.findall(re.escape(kw), text, re.IGNORECASE))
    return counts

def split_sentences(text: str):
    """简单中英句子切分"""
    if not text:
        return []
    text = re.sub(r'\s+', ' ', text).strip()
    parts = re.split(r'(?<=[。！？；.!?;])\s+', text)
    return [p.strip() for p in parts if len(p.strip()) >= 25]

def keyword_score(sentence: str, keywords):
    """句子相关性打分，仅用于内部排序"""
    total_hits = 0
    distinct = 0
    for kw in keywords:
        c = len(re.findall(re.escape(kw), sentence, re.IGNORECASE))
        if c > 0:
            total_hits += c
            distinct += 1
    if total_hits == 0:
        return 0, {}
    # 命中次数 + 覆盖关键词个数（让包含多个关键词的句子更靠前）
    score = total_hits * 3 + distinct * 2
    # 过长句子轻微惩罚（避免吞很长段）
    if len(sentence) > 300:
        score -= (len(sentence) - 300) // 50
    return score, {}

#摘录含有关键词的句子
def extract_keyword_sentences(text: str, keywords, top_n=8):
    sentences = split_sentences(text)
    scored = []
    for i, sent in enumerate(sentences):
        score, _hits = keyword_score(sent, keywords)
        if score > 0:
            scored.append((i, sent, score))

    if not scored:
        return []

    scored.sort(key=lambda x: x[2], reverse=True)
    top = scored[:top_n]
    top.sort(key=lambda x: x[0])  # 按原文顺序
    return [sent for _, sent, _ in top]


# =========================================================
# E. Word 输出（关键词标红 + 图表）
def build_keyword_regex(keywords):
    """
    构造一个“按长度从长到短”的正则，用于避免短词抢先匹配导致长词匹配不到。
    例如：["self", "self-esteem"] 会优先匹配 self-esteem
    """
    kws = [k for k in keywords if k and k.strip()]
    kws = sorted(kws, key=len, reverse=True)
    pattern = "(" + "|".join(re.escape(k) for k in kws) + ")"
    return re.compile(pattern, re.IGNORECASE)


def add_sentence_with_red_keywords(doc, sentence, keywords, bullet=True):
    """
    将 sentence 写入 doc。命中 keywords 的部分用红色标出。
    """
    if bullet:
        p = doc.add_paragraph(style='List Bullet')
    else:
        p = doc.add_paragraph()

    if not sentence:
        return

    rx = build_keyword_regex(keywords)

    last = 0
    for m in rx.finditer(sentence):
        start, end = m.span()
        # 前面的普通文本
        if start > last:
            p.add_run(sentence[last:start])
        # 命中关键词（红色）
        run = p.add_run(sentence[start:end])
        run.font.color.rgb = RGBColor(255, 0, 0)
        last = end

    # 末尾普通文本
    if last < len(sentence):
        p.add_run(sentence[last:])


def create_chart(keyword_counts, doc_title):
    if not any(keyword_counts.values()): return None
    plt.figure(figsize=(6, 3))
    plt.bar(keyword_counts.keys(), keyword_counts.values(), color='#6c5ce7')
    plt.title('Keyword Frequency')
    plt.tight_layout()
    img_path = os.path.join(CURRENT_DIR, f"temp_{abs(hash(doc_title))}.png")
    plt.savefig(img_path)
    plt.close()
    return img_path


# =========================================================
# F. 批量重命名
def batch_rename_pdfs(directory):
    print(f">>> [系统] 开始整理文件名...")

    if not os.path.exists(directory):
        print(">>> [错误] 目录不存在")
        return

    renamed_count = 0
    files = [f for f in os.listdir(directory) if f.lower().endswith('.pdf')]

    for idx, filename in enumerate(files):
        pdf_path = os.path.join(directory, filename)

        # 检查是否已处理
        if filename.startswith('(') and '[' in filename:
            continue

        # 检查中文硕博论文，如果是硕博论文就不重命名了，因为没有doi，并且容易出错，在知网上下载的文章基本都是以标题命名的，所以基本不需要处理
        if is_chinese_thesis(pdf_path):
            print(f"[{idx+1}] [跳过] 中文硕博论文: {filename[:20]}...")
            continue

        print(f"[{idx+1}] 处理中: {filename[:25]}...", end="")
        metadata = get_metadata_by_doi(pdf_path)
        new_filename = ""

        if metadata:
            c_author = clean_filename_component(metadata['author'])
            c_year = clean_filename_component(metadata['year'])
            c_journal = clean_filename_component(metadata['journal'])
            c_title = clean_filename_component(metadata['title'])

            base_meta_len = len(c_author) + len(c_year) + len(c_journal) + 20
            allowed_title_len = 180 - base_meta_len
            if allowed_title_len < 20: allowed_title_len = 20

            if len(c_title) > allowed_title_len:
                c_title = c_title[:allowed_title_len] + "..."

            base = f"({c_author}, {c_year}) {c_title} [{c_journal}]"
            new_filename = base + ".pdf"

        else:
            raw_title = extract_title_fallback(pdf_path)
            if raw_title:
                c_title = clean_filename_component(raw_title)
                if "学位论文" in c_title: continue
                new_filename = f"{c_title}.pdf"
            else:
                print(" -> 无法提取")
                continue

        if new_filename:
            target_path = os.path.join(directory, new_filename)
            if target_path != pdf_path:
                counter = 1
                root, ext = os.path.splitext(new_filename)
                while os.path.exists(target_path):
                    target_path = os.path.join(directory, f"{root} ({counter}){ext}")
                    counter += 1

                try:
                    os.rename(pdf_path, target_path)
                    print(f"\n    √ 重命名: {os.path.basename(target_path)}")
                    renamed_count += 1
                except Exception as e:
                    print(f" -> 失败: {e}")
            else:
                print(" -> 无需修改")

        if metadata: time.sleep(0.5)

    print(f"\n>>> 整理结束。重命名 {renamed_count} 个文件。")
    print("-" * 30)


def parse_filename_metadata(filename):
    """从文件名解析元数据"""
    filename_no_ext = os.path.splitext(filename)[0]
    info = {
        "title": filename_no_ext,
        "author": "----",
        "year": "----",
        "journal": "----"
    }

    # 解析格式: (Author, Year) Title [Journal]
    pattern_full = r'^\((.*?),\s*(\d{4})\)\s*(.*?)\s*\[(.*?)\]$'
    match = re.search(pattern_full, filename_no_ext)
    if match:
        info["author"] = match.group(1)
        info["year"] = match.group(2)
        info["title"] = match.group(3)
        info["journal"] = match.group(4)
        return info

    return info


# =========================================================
# 操作流程
def process_pdfs(folder_path, word_path, excel_path):
    # 1. 重命名
    batch_rename_pdfs(folder_path)

    if not os.path.exists(folder_path): return
    pdf_files = [f for f in os.listdir(folder_path) if f.lower().endswith('.pdf')]

    if not pdf_files:
        print("无 PDF 文件。")
        return

    doc = docx.Document()
    doc.add_heading('文献阅读总结报告', 0)
    doc.add_paragraph(f"生成日期: {time.strftime('%Y-%m-%d %H:%M')}")

    excel_data_list = []

    for idx, filename in enumerate(pdf_files):
        print(f"[{idx+1}/{len(pdf_files)}] 分析内容: {filename[:20]}...")
        file_path = os.path.join(folder_path, filename)

        # === 解析元数据 ===
        metadata = parse_filename_metadata(filename)

        # 将文件名加回列表
        excel_data_list.append({
            "序号": idx + 1,
            "文件名": filename,
            "作者": metadata['author'],
            "发表年份": metadata['year'],
            "期刊/来源": metadata['journal'],
            "文献名": metadata['title']
        })

        # === 生成 Word 内容 ===
        doc.add_heading(metadata['title'], level=1)

        p = doc.add_paragraph()
        run = p.add_run(f"期刊: {metadata['journal']} | 作者: {metadata['author']} | 年份: {metadata['year']}")
        run.bold = True
        run.font.color.rgb = RGBColor(0, 51, 102)
        run.font.size = Pt(10)

        # 读取内容（仅前 5 页用于摘要）
        full_text = ""
        try:
            reader = pypdf.PdfReader(file_path)
            for i in range(min(5, len(reader.pages))):
                extracted = reader.pages[i].extract_text()
                if extracted: full_text += extracted + "\n"
        except:
            doc.add_paragraph("[无法读取文本]")
            continue

        cleaned = re.sub(r'\s+', ' ', full_text).strip()

        # 摘要
        doc.add_heading('摘要 (Abstract)', level=2)
        abstract_text = extract_abstract_from_text(cleaned, max_chars=3500)
        if abstract_text:
            doc.add_paragraph(abstract_text)
        else:
            # 如果提取失败，取前 1200 字符
            doc.add_paragraph(cleaned[:1200].strip() + ("..." if len(cleaned) > 1200 else ""))

        # 关键词统计与摘录，排除参考文献
        body_text = read_body_text_excluding_references(file_path)
        kws = count_keywords_in_text(body_text, KEYWORDS)
        sentences = extract_keyword_sentences(body_text, KEYWORDS, top_n=8)

        img = create_chart(kws, filename)
        if img:
            doc.add_picture(img, width=Inches(4.5))
            try:
                os.remove(img)
            except:
                pass

        doc.add_heading('关键词相关摘录 (Keyword-relevant excerpts)', level=2)
        if sentences:
            for s in sentences:
                add_sentence_with_red_keywords(doc, s, KEYWORDS, bullet=True)
        else:
            doc.add_paragraph("（未在正文中找到与关键词明显相关的句子）")

        doc.add_page_break()

    # === 保存 Word ===
    try:
        doc.save(word_path)
        print(f"\n✅ Word 报告已生成: {word_path}")
    except Exception as e:
        print(f"❌ Word 保存失败: {e}")

    # === 保存 Excel ===
    try:
        if excel_data_list:
            df = pd.DataFrame(excel_data_list)
            df = df[["序号", "文件名", "作者", "发表年份", "期刊/来源", "文献名"]]
            df.to_excel(excel_path, index=False)
            print(f" Excel 清单已生成: {excel_path}")
        else:
            print(" 没有数据可导出到 Excel")
    except Exception as e:
        print(f" Excel 保存失败: {e}")


if __name__ == "__main__":
    process_pdfs(PDF_FOLDER_PATH, OUTPUT_WORD_PATH, OUTPUT_EXCEL_PATH)
