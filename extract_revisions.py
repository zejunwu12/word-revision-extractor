"""
Word文档修订提取汇总脚本

从Word文档（.doc/.docx）中提取三类修订信息（批注、插入、删除），
在原文件中定位修订位置，汇总生成Excel表格，修订部分以红色字体标注。

用法示例：
    # 传入原文件和意见文档目录
    python extract_revisions.py -s "原文件.doc" -d "修改意见"

    # 传入原文件和多个意见文档
    python extract_revisions.py -s "原文件.docx" -i "意见1.docx" "意见2.doc"

    # 指定输出路径
    python extract_revisions.py -s "原文件.doc" -d "修改意见" -o "汇总.xlsx"
"""

import os
import sys
import argparse
import tempfile
import shutil
import pythoncom
import win32com.client
from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Font, Alignment, Border, Side

SENTENCE_ENDERS = set('。；！？;!?…')

WD_REVISION_INSERT = 1
WD_REVISION_DELETE = 2
WD_REVISION_MOVED_FROM = 10
WD_REVISION_MOVED_TO = 11
WD_FORMAT_XML_DOCUMENT = 12

FIND_MAX_LEN = 200


def create_word_app():
    """创建独立的Word COM实例，每次调用均初始化COM线程"""
    pythoncom.CoInitialize()
    word_app = win32com.client.DispatchEx("Word.Application")
    word_app.Visible = False
    return word_app


def close_word_app(word_app):
    """关闭Word COM实例并释放COM线程"""
    try:
        word_app.Quit()
    except Exception:
        pass
    pythoncom.CoUninitialize()


def convert_doc_to_docx(doc_path, temp_dir):
    """
    将.doc格式文件转换为.docx格式

    Args:
        doc_path: .doc文件的路径
        temp_dir: 临时目录，用于存放转换后的.docx文件

    Returns:
        转换后.docx文件的路径
    """
    word_app = create_word_app()
    try:
        abs_path = os.path.abspath(doc_path)
        doc = word_app.Documents.Open(abs_path)
        basename = os.path.splitext(os.path.basename(doc_path))[0]
        docx_path = os.path.join(temp_dir, basename + "_converted.docx")
        doc.SaveAs(os.path.abspath(docx_path), FileFormat=WD_FORMAT_XML_DOCUMENT)
        doc.Close(False)
        return docx_path
    finally:
        close_word_app(word_app)


def get_dept_name(filepath):
    """从文件名中提取部门/企业名称（去掉扩展名）"""
    basename = os.path.splitext(os.path.basename(filepath))[0]
    return basename


def clean_text(text):
    """
    清理Word文本：将段落标记\\r转为换行符\\n，保留段落结构

    Word COM中\\r(0x0D)表示段落标记，转换为\\n以便在Excel中正确显示换行。
    """
    if not text:
        return ""
    return text.replace('\r', '\n')


def find_sentence_start(text, pos):
    """从pos位置向前搜索，找到包含pos的句子的起始位置"""
    for i in range(pos - 1, -1, -1):
        if text[i] in SENTENCE_ENDERS or text[i] == '\n':
            return i + 1
    return 0


def find_sentence_end(text, pos):
    """从pos位置向后搜索，找到包含pos的句子的结束位置（含结束符）"""
    for i in range(pos, len(text)):
        if text[i] in SENTENCE_ENDERS or text[i] == '\n':
            return i + 1
    return len(text)


def extract_context_for_comment(para_text, scope_start_offset, scope_end_offset):
    """
    为批注提取原文内容，扩展到句子边界

    Returns:
        (before, highlight, after) 三元组
    """
    scope_start_offset = max(0, scope_start_offset)
    scope_end_offset = max(scope_start_offset, scope_end_offset)
    sent_start = find_sentence_start(para_text, scope_start_offset)
    sent_end = find_sentence_end(para_text, max(0, scope_end_offset - 1))

    before = para_text[sent_start:scope_start_offset]
    highlight = para_text[scope_start_offset:scope_end_offset]
    after = para_text[scope_end_offset:sent_end]

    return before, highlight, after


def extract_context_for_revision(para_text, rev_start_offset, rev_end_offset, sentences_before=1, sentences_after=1):
    """
    为插入/删除/修改提取原文内容，包含前后各N句上下文

    Returns:
        (before, highlight, after) 三元组
    """
    rev_start_offset = max(0, rev_start_offset)
    rev_end_offset = max(rev_start_offset, rev_end_offset)
    sent_start = find_sentence_start(para_text, rev_start_offset)
    sent_end = find_sentence_end(para_text, max(0, rev_end_offset - 1))

    ctx_start = sent_start
    for _ in range(sentences_before):
        if ctx_start <= 0:
            break
        prev_sent_end = ctx_start
        for i in range(ctx_start - 1, -1, -1):
            if para_text[i] in SENTENCE_ENDERS or para_text[i] == '\n':
                prev_sent_end = i + 1
                break
        ctx_start = find_sentence_start(para_text, prev_sent_end)

    ctx_end = sent_end
    for _ in range(sentences_after):
        if ctx_end >= len(para_text):
            break
        next_end = find_sentence_end(para_text, ctx_end)
        if next_end == ctx_end:
            break
        ctx_end = next_end

    before = para_text[ctx_start:rev_start_offset]
    highlight = para_text[rev_start_offset:rev_end_offset]
    after = para_text[rev_end_offset:ctx_end]

    return before, highlight, after


def get_page_line(range_obj):
    """获取Word Range的页码和行号，无法获取时返回(0, 0)"""
    page = range_obj.Information(3)
    line = range_obj.Information(10)
    if page == -1 or line == -1:
        return 0, 0
    return page, line


def prepare_find_text(text):
    """
    准备Word COM Find搜索字符串

    处理：换行符转为Word查找通配符^p，截断至FIND_MAX_LEN字符
    """
    find_text = text.replace('\n', '^p')
    if len(find_text) > FIND_MAX_LEN:
        find_text = find_text[:FIND_MAX_LEN]
        if find_text.endswith('^') and not find_text.endswith('^p'):
            find_text = find_text[:-1]
    return find_text


def find_text_in_doc(doc, search_text):
    """
    在Word文档中搜索文本，返回找到的Range对象

    先尝试完整搜索，失败后逐步缩短搜索字符串重试。

    Args:
        doc: Word COM Document对象
        search_text: 要搜索的文本（clean_text后的文本）

    Returns:
        找到的Range对象，未找到返回None
    """
    find_str = prepare_find_text(search_text)

    search_range = doc.Content.Duplicate
    search_range.Find.ClearFormatting()
    search_range.Find.Text = find_str
    search_range.Find.MatchCase = True
    search_range.Find.MatchWholeWord = False
    search_range.Find.MatchWildcards = False
    search_range.Find.Forward = True

    if search_range.Find.Execute():
        return search_range

    # 完整搜索失败，尝试缩短搜索字符串
    for trunc_len in [100, 50, 30]:
        if len(search_text) <= trunc_len:
            break
        short_str = prepare_find_text(search_text[:trunc_len])
        search_range = doc.Content.Duplicate
        search_range.Find.ClearFormatting()
        search_range.Find.Text = short_str
        search_range.Find.MatchCase = True
        search_range.Find.MatchWholeWord = False
        search_range.Find.MatchWildcards = False
        search_range.Find.Forward = True
        if search_range.Find.Execute():
            return search_range

    return None


def find_text_with_context(doc, search_key, text_before='', text_after=''):
    """
    在Word文档中搜索文本，优先使用上下文精确定位

    搜索策略：
        1. 如果有 text_before，先搜索 text_before，在其后搜索 search_key
        2. 如果有 text_after，先搜索 text_after，在其前搜索 search_key
        3. 直接搜索 search_key

    Args:
        doc: Word COM Document对象
        search_key: 要搜索的文本
        text_before: 搜索键前面的上下文文本
        text_after: 搜索键后面的上下文文本

    Returns:
        找到的Range对象，未找到返回None
    """
    ctx_search_len = 200

    if text_before and len(text_before) >= 2:
        ctx_str = text_before[-ctx_search_len:] if len(text_before) > ctx_search_len else text_before
        ctx_range = find_text_in_doc(doc, ctx_str)
        if not ctx_range:
            for trunc_len in [len(ctx_str) - 2, len(ctx_str) // 2, max(len(ctx_str) // 4, 4)]:
                if trunc_len < 2:
                    break
                ctx_range = find_text_in_doc(doc, ctx_str[:trunc_len])
                if ctx_range:
                    break
        if ctx_range:
            if search_key == text_before:
                return ctx_range
            search_start = ctx_range.End
            search_end = min(search_start + 500, doc.Content.End)
            try:
                local_range = doc.Range(search_start, search_end)
                local_range.Find.ClearFormatting()
                find_str = prepare_find_text(search_key)
                local_range.Find.Text = find_str
                local_range.Find.MatchCase = True
                local_range.Find.MatchWholeWord = False
                local_range.Find.MatchWildcards = False
                local_range.Find.Forward = True
                if local_range.Find.Execute():
                    return local_range
            except Exception:
                pass

    if text_after and len(text_after) >= 2:
        ctx_str = text_after[:ctx_search_len] if len(text_after) > ctx_search_len else text_after
        ctx_range = find_text_in_doc(doc, ctx_str)
        if not ctx_range:
            for trunc_len in [len(ctx_str) - 2, len(ctx_str) // 2, max(len(ctx_str) // 4, 4)]:
                if trunc_len < 2:
                    break
                ctx_range = find_text_in_doc(doc, ctx_str[-trunc_len:])
                if ctx_range:
                    break
        if ctx_range:
            if search_key == text_after:
                return ctx_range
            search_end = ctx_range.Start
            search_start = max(search_end - 500, doc.Content.Start)
            try:
                local_range = doc.Range(search_start, search_end)
                local_range.Find.ClearFormatting()
                find_str = prepare_find_text(search_key)
                local_range.Find.Text = find_str
                local_range.Find.MatchCase = True
                local_range.Find.MatchWholeWord = False
                local_range.Find.MatchWildcards = False
                local_range.Find.Forward = True
                if local_range.Find.Execute():
                    return local_range
            except Exception:
                pass

    return find_text_in_doc(doc, search_key)


def extract_revision_anchors(docx_path, dept_name):
    """
    第一步：从修订文件中提取修订锚点信息

    仅提取修订的类型、修改建议和在原文件中定位所需的搜索文本，
    不获取页码行号和原文内容（这些在第二步从原文件获取）。

    每个锚点包含：
        - type: 修订类型（comment/insertion/deletion/modification/move）
        - dept: 部门名称
        - suggestion: 修改建议
        - search_key: 在原文件中搜索定位用的文本
        - search_key_type: 'exact'(文本在原文件中存在) 或 'before'(插入点前的文本)

    search_key_type说明：
        - 'exact': search_key文本在原文件中存在，找到后直接标红
        - 'before': search_key是插入点前的文本，插入位置在该文本末尾，
                    原文件中无对应文本可标红
    """
    word_app = create_word_app()
    anchors = []

    try:
        abs_path = os.path.abspath(docx_path)
        doc = word_app.Documents.Open(abs_path)

        try:
            # === 提取批注锚点 ===
            for i in range(1, doc.Comments.Count + 1):
                try:
                    comment = doc.Comments(i)
                    scope = comment.Scope

                    scope_text = clean_text(scope.Text)
                    comment_text = clean_text(comment.Range.Text).strip('\n')

                    # 提取批注scope的上下文，用于在原文件中精确定位
                    text_before = ""
                    text_after = ""
                    try:
                        scope_para = scope.Paragraphs(1).Range
                        if scope.Start > scope_para.Start:
                            text_before = clean_text(doc.Range(scope_para.Start, scope.Start).Text).strip('\n')
                        if scope.End < scope_para.End:
                            text_after = clean_text(doc.Range(scope.End, scope_para.End).Text).strip('\n')
                    except Exception:
                        pass

                    if scope_text.strip('\n'):
                        search_key = scope_text.strip('\n')
                        search_key_type = 'exact'
                    else:
                        scope_para = scope.Paragraphs(1).Range
                        scope_para_text = clean_text(scope_para.Text).strip('\n')
                        if scope_para_text:
                            search_key = scope_para_text
                            search_key_type = 'scope_position'
                        else:
                            search_key = ''
                            search_key_type = 'none'

                    anchors.append({
                        'type': 'comment',
                        'dept': dept_name,
                        'suggestion': comment_text if comment_text else "",
                        'search_key': search_key,
                        'search_key_type': search_key_type,
                        'text_before': text_before,
                        'text_after': text_after,
                    })
                except Exception as e:
                    print(f"  警告：提取第{i}条批注锚点时出错：{e}")

            # === 提取修订锚点 ===
            raw_revs = []
            moved_froms = []
            moved_tos = []
            for i in range(1, doc.Revisions.Count + 1):
                try:
                    rev = doc.Revisions(i)
                    rev_type = rev.Type

                    if rev_type == WD_REVISION_INSERT:
                        mapped_type = 'insertion'
                    elif rev_type == WD_REVISION_DELETE:
                        mapped_type = 'deletion'
                    elif rev_type == WD_REVISION_MOVED_FROM:
                        mapped_type = None
                    elif rev_type == WD_REVISION_MOVED_TO:
                        mapped_type = None
                    else:
                        continue

                    rev_text = clean_text(rev.Range.Text)

                    if rev.Range.Start >= doc.Content.End:
                        continue

                    if not rev_text.strip():
                        continue

                    # 获取插入点前的文本（用于在原文件中定位插入位置）
                    para = rev.Range.Paragraphs(1).Range
                    para_start = para.Start
                    para_end = para.End
                    text_before = ""
                    if rev.Range.Start > para_start:
                        try:
                            text_before = clean_text(doc.Range(para_start, rev.Range.Start).Text).strip('\n')
                        except Exception:
                            pass

                    text_after = ""
                    if rev.Range.End < para_end:
                        try:
                            text_after = clean_text(doc.Range(rev.Range.End, para_end).Text).strip('\n')
                        except Exception:
                            pass

                    if not text_before and not text_after:
                        try:
                            prev_para = rev.Range.Paragraphs(1).Previous()
                            if prev_para:
                                text_before = clean_text(prev_para.Range.Text).strip('\n')
                        except Exception:
                            pass

                    entry = {
                        'type': mapped_type,
                        'text': rev_text,
                        'start': rev.Range.Start,
                        'end': rev.Range.End,
                        'text_before': text_before,
                        'text_after': text_after,
                    }

                    if mapped_type is not None:
                        raw_revs.append(entry)
                    elif rev_type == WD_REVISION_MOVED_FROM:
                        entry['type'] = 'moved_from'
                        moved_froms.append(entry)
                    elif rev_type == WD_REVISION_MOVED_TO:
                        entry['type'] = 'moved_to'
                        moved_tos.append(entry)
                except Exception as e:
                    print(f"  警告：提取第{i}条修订锚点时出错：{e}")

            # === 配对移动修订 ===
            move_items = []
            for mf, mt in zip(moved_froms, moved_tos):
                move_items.append({
                    'type': 'move',
                    'text': mf['text'],
                    'text_before': mf['text_before'],
                    'text_after': mf['text_after'],
                })

            # === 合并删除+插入为修改 ===
            combined = combine_revision_pairs(raw_revs)

            # === 为每个修订构建锚点 ===
            all_items = move_items + combined
            for item in all_items:
                if item['type'] == 'modification':
                    del_text = item['delete_text'].strip('\n')
                    ins_text = item['insert_text'].strip('\n')
                    if del_text == ins_text:
                        suggestion = f"移动：{del_text}"
                    else:
                        suggestion = f"修改：将{del_text}改为{ins_text}"
                    anchors.append({
                        'type': item['type'],
                        'dept': dept_name,
                        'suggestion': suggestion,
                        'search_key': del_text,
                        'search_key_type': 'exact',
                        'text_before': item.get('text_before', ''),
                        'text_after': item.get('text_after', ''),
                    })
                elif item['type'] == 'move':
                    from_text = item['text'].strip('\n')
                    anchors.append({
                        'type': item['type'],
                        'dept': dept_name,
                        'suggestion': f"移动：{from_text}",
                        'search_key': from_text,
                        'search_key_type': 'exact',
                    })
                elif item['type'] == 'insertion':
                    ins_text = item['text'].strip('\n')
                    if item.get('text_before'):
                        search_key = item['text_before']
                        search_key_type = 'before'
                    elif item.get('text_after'):
                        search_key = item['text_after']
                        search_key_type = 'after'
                    else:
                        search_key = ''
                        search_key_type = 'none'
                    anchors.append({
                        'type': item['type'],
                        'dept': dept_name,
                        'suggestion': f"插入：{ins_text}",
                        'search_key': search_key,
                        'search_key_type': search_key_type,
                        'insert_text': ins_text,
                        'text_before': item.get('text_before', ''),
                        'text_after': item.get('text_after', ''),
                    })
                else:  # deletion
                    del_text = item['text'].strip('\n')
                    anchors.append({
                        'type': item['type'],
                        'dept': dept_name,
                        'suggestion': f"删除：{del_text}",
                        'search_key': del_text,
                        'search_key_type': 'exact',
                        'text_before': item.get('text_before', ''),
                        'text_after': item.get('text_after', ''),
                    })
        finally:
            doc.Close(False)
    finally:
        close_word_app(word_app)

    return anchors


def combine_revision_pairs(raw_revs):
    """
    合并同一位置的删除+插入修订为"修改"类型

    合并逻辑：
        - 删除+插入（标准顺序）：端点相同或范围重叠
        - 插入+删除（插入在前）：范围重叠
    """
    if not raw_revs:
        return []

    sorted_revs = sorted(raw_revs, key=lambda r: (r['start'], r['end']))

    combined = []
    j = 0
    while j < len(sorted_revs):
        rev = sorted_revs[j]

        if j + 1 < len(sorted_revs):
            next_rev = sorted_revs[j + 1]

            ranges_overlap = (
                rev['start'] < next_rev['end'] and next_rev['start'] < rev['end']
            )
            same_position = (
                rev['end'] == next_rev['start'] or
                rev['start'] == next_rev['start'] or
                ranges_overlap
            )

            if same_position:
                if rev['type'] == 'deletion' and next_rev['type'] == 'insertion':
                    combined.append({
                        'type': 'modification',
                        'delete_text': rev['text'],
                        'insert_text': next_rev['text'],
                        'text_before': rev.get('text_before', ''),
                        'text_after': next_rev.get('text_after', ''),
                    })
                    j += 2
                    continue
                elif rev['type'] == 'insertion' and next_rev['type'] == 'deletion':
                    combined.append({
                        'type': 'modification',
                        'delete_text': next_rev['text'],
                        'insert_text': rev['text'],
                        'text_before': rev.get('text_before', ''),
                        'text_after': next_rev.get('text_after', ''),
                    })
                    j += 2
                    continue

        combined.append(rev)
        j += 1

    return combined


def locate_in_original(original_docx_path, all_anchors):
    """
    第二步：在原文件中定位每条修订，获取页码行号和原文内容

    对每个锚点的search_key，使用Word COM Find在原文件中搜索定位，
    然后从原文件中提取页码行号和原文内容（含标红）。

    search_key_type处理：
        - 'exact': search_key在原文件中存在，找到后标红该文本
        - 'before': search_key是插入点前的文本，插入位置在找到文本的末尾，
                    原文件中无对应文本可标红
        - 'after': search_key是插入点后的文本，插入位置在找到文本的开头
        - 'none': 无搜索键，无法定位
    """
    word_app = create_word_app()
    revisions = []

    try:
        abs_path = os.path.abspath(original_docx_path)
        doc = word_app.Documents.Open(abs_path)

        try:
            for anchor in all_anchors:
                search_key = anchor['search_key']
                search_key_type = anchor['search_key_type']

                if not search_key or search_key_type == 'none':
                    revisions.append({
                        'type': anchor['type'],
                        'dept': anchor['dept'],
                        'before': '',
                        'highlight': search_key[:50] if search_key else '（无法定位）',
                        'after': '',
                        'suggestion': anchor['suggestion'],
                        'page': 0,
                        'line': 0,
                    })
                    continue

                # 在原文件中搜索定位
                text_before = anchor.get('text_before', '')
                text_after = anchor.get('text_after', '')
                found_range = find_text_with_context(doc, search_key, text_before, text_after)

                if not found_range:
                    revisions.append({
                        'type': anchor['type'],
                        'dept': anchor['dept'],
                        'before': '',
                        'highlight': search_key[:50],
                        'after': '',
                        'suggestion': anchor['suggestion'],
                        'page': 0,
                        'line': 0,
                    })
                    continue

                # 获取页码行号和所在段落文本
                para = found_range.Paragraphs(1).Range
                para_text = clean_text(para.Text)
                para_start = para.Start

                para_count = found_range.Paragraphs.Count

                if search_key_type == 'exact':
                    page, line = get_page_line(found_range)
                    key_stripped = search_key.strip('\n')

                    if para_count > 1 and '\n' in key_stripped:
                        multi_text = clean_text(found_range.Text)
                        first_para_text = para_text.rstrip('\n')

                        key_pos = first_para_text.find(key_stripped.split('\n')[0])
                        if key_pos < 0:
                            key_pos = found_range.Start - para_start

                        highlight = multi_text.rstrip('\n')
                        before = ''
                        after = ''

                        if anchor['type'] == 'comment':
                            if key_pos > 0:
                                sent_start = find_sentence_start(first_para_text, key_pos)
                                before = first_para_text[sent_start:key_pos]
                            try:
                                last_para = found_range.Paragraphs(para_count).Range
                                last_para_text = clean_text(last_para.Text)
                                last_key_part = key_stripped.split('\n')[-1]
                                remaining_start = last_para_text.find(last_key_part)
                                if remaining_start >= 0:
                                    after_start = remaining_start + len(last_key_part)
                                    after = last_para_text[after_start:]
                                    sent_end = find_sentence_end(last_para_text, max(0, after_start - 1))
                                    after = last_para_text[after_start:sent_end]
                            except Exception:
                                pass
                        else:
                            if key_pos > 0:
                                sent_start = find_sentence_start(first_para_text, key_pos)
                                before = first_para_text[sent_start:key_pos]
                                if sent_start > 0:
                                    for _ in range(1):
                                        prev_end = sent_start
                                        for ci in range(sent_start - 1, -1, -1):
                                            if first_para_text[ci] in SENTENCE_ENDERS or first_para_text[ci] == '\n':
                                                prev_end = ci + 1
                                                break
                                        ctx_start = find_sentence_start(first_para_text, prev_end)
                                        before = first_para_text[ctx_start:key_pos]
                                        break
                            else:
                                try:
                                    para_idx = para.Paragraphs(1).Range.Start
                                    for pi in range(1, doc.Paragraphs.Count + 1):
                                        if doc.Paragraphs(pi).Range.Start == para_idx:
                                            if pi > 1:
                                                prev_para_text = clean_text(doc.Paragraphs(pi - 1).Range.Text).rstrip('\n')
                                                if prev_para_text:
                                                    before = prev_para_text[find_sentence_start(prev_para_text, len(prev_para_text) - 1):]
                                            break
                                except Exception:
                                    pass

                            if not after:
                                try:
                                    last_para_idx = found_range.Paragraphs(para_count).Range.Start
                                    for pi in range(1, doc.Paragraphs.Count + 1):
                                        if doc.Paragraphs(pi).Range.Start == last_para_idx:
                                            if pi < doc.Paragraphs.Count:
                                                next_para_text = clean_text(doc.Paragraphs(pi + 1).Range.Text).rstrip('\n')
                                                if next_para_text:
                                                    after = next_para_text[:find_sentence_end(next_para_text, 0)]
                                            break
                                except Exception:
                                    pass
                    else:
                        key_pos = para_text.find(key_stripped)

                        if key_pos >= 0:
                            highlight_start = key_pos
                            highlight_end = key_pos + len(key_stripped)
                        else:
                            highlight_start = found_range.Start - para_start
                            highlight_end = found_range.End - para_start

                        highlight_start = max(0, min(highlight_start, len(para_text)))
                        highlight_end = max(0, min(highlight_end, len(para_text)))

                        if anchor['type'] == 'comment':
                            before, highlight, after = extract_context_for_comment(
                                para_text, highlight_start, highlight_end
                            )
                        else:
                            covers_para = (
                                highlight_start <= len(para_text) - len(para_text.rstrip('\n'))
                                and highlight_end >= len(para_text.rstrip('\n'))
                            )
                            if covers_para:
                                highlight = para_text.rstrip('\n')
                                before = ''
                                after = ''
                                try:
                                    para_idx = para.Paragraphs(1).Range.Start
                                    for pi in range(1, doc.Paragraphs.Count + 1):
                                        if doc.Paragraphs(pi).Range.Start == para_idx:
                                            if pi > 1:
                                                prev_para_text = clean_text(doc.Paragraphs(pi - 1).Range.Text).rstrip('\n')
                                                if prev_para_text:
                                                    before = prev_para_text[find_sentence_start(prev_para_text, len(prev_para_text) - 1):]
                                            if pi < doc.Paragraphs.Count:
                                                next_para_text = clean_text(doc.Paragraphs(pi + 1).Range.Text).rstrip('\n')
                                                if next_para_text:
                                                    after = next_para_text[:find_sentence_end(next_para_text, 0)]
                                            break
                                except Exception:
                                    pass
                            else:
                                before, highlight, after = extract_context_for_comment(
                                    para_text, highlight_start, highlight_end
                                )

                elif search_key_type == 'before':
                    insert_text = anchor.get('insert_text', '')
                    found_end_offset = found_range.End - para_start
                    found_end_offset = max(0, min(found_end_offset, len(para_text)))
                    found_start_offset = found_range.Start - para_start
                    found_start_offset = max(0, min(found_start_offset, len(para_text)))

                    if found_start_offset == 0 and found_end_offset >= len(para_text.rstrip('\n')):
                        before = para_text.rstrip('\n')
                        highlight = insert_text
                        after = ''
                        try:
                            para_idx = para.Paragraphs(1).Range.Start
                            for pi in range(1, doc.Paragraphs.Count + 1):
                                if doc.Paragraphs(pi).Range.Start == para_idx:
                                    if pi < doc.Paragraphs.Count:
                                        next_para_range = doc.Paragraphs(pi + 1).Range
                                        after = clean_text(next_para_range.Text).rstrip('\n')
                                        page, line = get_page_line(next_para_range)
                                    break
                        except Exception:
                            pass
                        if page == 0:
                            end_point = doc.Range(found_range.End, found_range.End)
                            page, line = get_page_line(end_point)
                    else:
                        end_point = doc.Range(found_range.End, found_range.End)
                        page, line = get_page_line(end_point)
                        ctx_before, _, ctx_after = extract_context_for_revision(
                            para_text, found_end_offset, found_end_offset,
                            sentences_before=1, sentences_after=1,
                        )
                        before = ctx_before
                        highlight = insert_text
                        after = ctx_after

                elif search_key_type == 'after':
                    insert_text = anchor.get('insert_text', '')
                    start_point = doc.Range(found_range.Start, found_range.Start)
                    page, line = get_page_line(start_point)

                    found_start_offset = found_range.Start - para_start
                    found_start_offset = max(0, min(found_start_offset, len(para_text)))
                    found_end_offset = found_range.End - para_start
                    found_end_offset = max(0, min(found_end_offset, len(para_text)))

                    if found_start_offset == 0 and found_end_offset >= len(para_text.rstrip('\n')):
                        before = ''
                        highlight = insert_text
                        after = para_text.rstrip('\n')
                        try:
                            para_idx = para.Paragraphs(1).Range.Start
                            for pi in range(1, doc.Paragraphs.Count + 1):
                                if doc.Paragraphs(pi).Range.Start == para_idx:
                                    if pi > 1:
                                        before = clean_text(doc.Paragraphs(pi - 1).Range.Text).rstrip('\n')
                                    break
                        except Exception:
                            pass
                    else:
                        ctx_before, _, ctx_after = extract_context_for_revision(
                            para_text, found_start_offset, found_start_offset,
                            sentences_before=1, sentences_after=1,
                        )
                        before = ctx_before
                        highlight = insert_text
                        after = ctx_after

                elif search_key_type == 'scope_position':
                    page, line = get_page_line(found_range)
                    before = para_text.rstrip('\n')
                    highlight = ''
                    after = ''

                revisions.append({
                    'type': anchor['type'],
                    'dept': anchor['dept'],
                    'before': before,
                    'highlight': highlight,
                    'after': after,
                    'suggestion': anchor['suggestion'],
                    'page': page,
                    'line': line,
                })
        finally:
            doc.Close(False)
    finally:
        close_word_app(word_app)

    return revisions


def build_excel(all_revisions, output_path):
    """
    将所有修订信息生成Excel汇总表

    Excel列定义：
        A列 - 序号
        B列 - 部门/企业
        C列 - 原文位置（第X页第X行，来自原文件）
        D列 - 原文内容（修订部分红色字体标注，来自原文件）
        E列 - 修改建议
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "修改意见汇总"

    headers = ['序号', '部门/企业', '原文位置', '原文内容（标红部分）', '修改建议']
    header_font = Font(name='宋体', size=11, bold=True)
    header_alignment = Alignment(horizontal='center', vertical='center')
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin'),
    )

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = thin_border

    normal_font = InlineFont(rFont='宋体', sz=10, color='FF000000')
    red_font = InlineFont(rFont='宋体', sz=10, color='FFFF0000')
    data_font = Font(name='宋体', size=10)
    wrap_alignment = Alignment(vertical='center', wrap_text=True)
    center_alignment = Alignment(horizontal='center', vertical='center')

    for idx, rev in enumerate(all_revisions, 1):
        row = idx + 1

        cell = ws.cell(row=row, column=1, value=idx)
        cell.font = data_font
        cell.alignment = center_alignment
        cell.border = thin_border

        cell = ws.cell(row=row, column=2, value=rev['dept'])
        cell.font = data_font
        cell.alignment = Alignment(vertical='center')
        cell.border = thin_border

        page_val = rev['page'] if rev['page'] else '?'
        line_val = rev['line'] if rev['line'] else '?'
        location = f"第{page_val}页第{line_val}行"
        cell = ws.cell(row=row, column=3, value=location)
        cell.font = data_font
        cell.alignment = Alignment(vertical='center')
        cell.border = thin_border

        blocks = []
        if rev['before']:
            blocks.append(TextBlock(normal_font, rev['before']))
        if rev['highlight']:
            blocks.append(TextBlock(red_font, rev['highlight']))
        if rev['after']:
            blocks.append(TextBlock(normal_font, rev['after']))

        if blocks:
            cell = ws.cell(row=row, column=4)
            cell.value = CellRichText(*blocks)
        else:
            cell = ws.cell(row=row, column=4, value="")
        cell.alignment = wrap_alignment
        cell.border = thin_border

        cell = ws.cell(row=row, column=5, value=rev['suggestion'])
        cell.font = data_font
        cell.alignment = wrap_alignment
        cell.border = thin_border

    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 70
    ws.column_dimensions['E'].width = 70

    wb.save(output_path)


def parse_args():
    """解析命令行参数"""
    parser = argparse.ArgumentParser(
        description='从Word文档中提取修订信息，在原文件中定位，汇总生成Excel表格'
    )
    parser.add_argument(
        '-s', '--src',
        required=True,
        help='原文件路径（.doc/.docx），用于获取准确的页码行号和原文内容'
    )
    parser.add_argument(
        '-i', '--input-file',
        nargs='+',
        default=[],
        help='直接指定意见文档文件路径（支持.doc/.docx，可指定多个）'
    )
    parser.add_argument(
        '-d', '--input-dir',
        nargs='+',
        default=[],
        help='指定意见文档所在目录路径（自动扫描目录下所有.doc/.docx文件，可指定多个）'
    )
    parser.add_argument(
        '-o', '--output',
        default=None,
        help='输出Excel文件路径（默认：当前目录下的 修改意见汇总.xlsx）'
    )
    return parser.parse_args()


def collect_opinion_files(file_paths, dir_paths):
    """
    从文件路径和目录路径中收集所有Word文档文件

    Args:
        file_paths: 用户通过-i指定的文件路径列表
        dir_paths: 用户通过-d指定的目录路径列表

    Returns:
        收集到的Word文件绝对路径列表
    """
    opinion_files = []

    for p in file_paths:
        abs_p = os.path.abspath(p)
        if not os.path.isfile(abs_p):
            print(f"警告：文件不存在：{p}")
            continue
        if abs_p.lower().endswith(('.docx', '.doc')):
            opinion_files.append(abs_p)
        else:
            print(f"警告：跳过非Word文件：{p}")

    for p in dir_paths:
        abs_p = os.path.abspath(p)
        if not os.path.isdir(abs_p):
            print(f"警告：目录不存在：{p}")
            continue
        for f in sorted(os.listdir(abs_p)):
            if f.startswith('~$'):
                continue
            if f.lower().endswith(('.docx', '.doc')):
                opinion_files.append(os.path.join(abs_p, f))

    return opinion_files


def main():
    """主流程：解析参数 → 收集文件 → 转换格式 → 提取锚点 → 在原文件定位 → 生成Excel"""
    args = parse_args()

    if not args.input_file and not args.input_dir:
        print("错误：请通过 -i 指定文件或通过 -d 指定目录！")
        sys.exit(1)

    # 校验原文件
    original_path = os.path.abspath(args.src)
    if not os.path.isfile(original_path):
        print(f"错误：原文件不存在：{args.src}")
        sys.exit(1)

    # 收集意见文档
    opinion_files = collect_opinion_files(args.input_file, args.input_dir)
    if not opinion_files:
        print("错误：未找到任何意见文档！")
        sys.exit(1)

    # 确定输出路径
    output_path = args.output
    if output_path is None:
        output_path = os.path.join(os.getcwd(), "修改意见汇总.xlsx")
    output_path = os.path.abspath(output_path)

    print("=" * 60)
    print("Word文档修订提取汇总")
    print("=" * 60)
    print(f"\n原文件：{os.path.basename(original_path)}")
    print(f"找到 {len(opinion_files)} 个意见文档：")
    for f in opinion_files:
        print(f"  - {os.path.basename(f)}")

    temp_dir = tempfile.mkdtemp()

    try:
        # 预处理：转换.doc为.docx
        # 原文件转换
        if original_path.lower().endswith('.doc'):
            print(f"\n转换原文件：{os.path.basename(original_path)} -> .docx")
            original_docx = convert_doc_to_docx(original_path, temp_dir)
            if not original_docx or not os.path.exists(original_docx):
                print("  原文件转换失败！")
                return
            print("  转换成功")
        else:
            original_docx = original_path

        # 意见文档转换
        docx_files = []
        for f in opinion_files:
            dept = get_dept_name(f)
            if f.lower().endswith('.doc'):
                print(f"\n转换：{os.path.basename(f)} -> .docx")
                docx_path = convert_doc_to_docx(f, temp_dir)
                if docx_path and os.path.exists(docx_path):
                    print("  转换成功")
                    docx_files.append((docx_path, dept))
                else:
                    print("  转换失败！")
            else:
                docx_files.append((f, dept))

        # 第一步：从修订文件提取锚点
        all_anchors = []
        for docx_path, dept_name in docx_files:
            print(f"\n提取修订锚点：{dept_name}")
            try:
                anchors = extract_revision_anchors(docx_path, dept_name)
                print(f"  找到 {len(anchors)} 条修订锚点")
                all_anchors.extend(anchors)
            except Exception as e:
                print(f"  错误：提取锚点失败：{e}")

        if not all_anchors:
            print("\n未找到任何修订！")
            return

        # 第二步：在原文件中定位
        print(f"\n在原文件中定位 {len(all_anchors)} 条修订...")
        all_revisions = locate_in_original(original_docx, all_anchors)

        # 统计定位失败的数量
        failed = sum(1 for r in all_revisions if r['page'] == 0 and r['line'] == 0)
        if failed:
            print(f"  警告：{failed} 条修订在原文件中未找到对应位置")

        # 按部门、页码、行号排序
        all_revisions.sort(key=lambda r: (r['dept'], r.get('page', 0) or 0, r.get('line', 0) or 0))

        # 第三步：生成Excel
        print(f"\n共 {len(all_revisions)} 条修订，生成Excel汇总表...")
        build_excel(all_revisions, output_path)
        print(f"\nExcel已保存至：{output_path}")
    finally:
        try:
            shutil.rmtree(temp_dir)
        except Exception:
            pass

    print("\n完成！")


if __name__ == '__main__':
    main()
