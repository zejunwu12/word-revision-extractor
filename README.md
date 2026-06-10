# Word文档修订提取汇总脚本

## 用法

```bash
# 传入原文件 + 意见文档目录
python extract_revisions.py -s "原文件.doc" -d "修改意见"

# 传入原文件 + 多个意见文档
python extract_revisions.py -s "原文件.docx" -i "意见1.docx" "意见2.doc"

# 指定输出路径
python extract_revisions.py -s "原文件.doc" -d "修改意见" -o "汇总.xlsx"
```

| 参数 | 必需 | 说明 |
|------|------|------|
| `-s` / `--src` | 是 | 原文件路径（.doc/.docx），用于获取页码行号和原文内容 |
| `-i` / `--input-file` | 否 | 意见文档文件路径，可指定多个 |
| `-d` / `--input-dir` | 否 | 意见文档目录，自动扫描.doc/.docx |
| `-o` / `--output` | 否 | 输出Excel路径，默认当前目录下"修改意见汇总.xlsx" |

部门名称取自意见文档文件名（去掉扩展名）。

## 架构：两步法

修订文件中的页码行号和段落文本是修订后状态，必须在原文件上定位才准确。

```
修订文件 ──提取锚点──► 锚点列表 ──原文件定位──► 修订列表 ──生成Excel──► 输出
```

## 第一步：提取锚点

通过Word COM打开修订文件，提取三类修订的定位信息。

### 修订类型与COM对象

| 类型 | COM对象 | 过滤条件 |
|------|---------|---------|
| 批注 | `doc.Comments` | - |
| 插入 | `doc.Revisions` Type=1 | - |
| 删除 | `doc.Revisions` Type=2 | - |
| 移动 | MovedFrom(10)+MovedTo(11)配对 | - |

### 关键处理

- **合并修改**：同一位置的删除+插入 → "修改"（`combine_revision_pairs`）
- **过滤**：纯空格/空行/段落标记跳过（`not rev_text.strip()`）、超出文档范围的幽灵修订跳过
- **上下文提取**：批注scope前后、插入/删除位置前后的段落文本，用于精确定位

### 锚点结构

```python
{
    'type': 'comment|insertion|deletion|modification|move',
    'dept': '部门名称',
    'suggestion': '修改建议',
    'search_key': '原文件搜索文本',
    'search_key_type': 'exact|before|after|scope_position|none',
    'text_before': 'search_key前上下文',
    'text_after': 'search_key后上下文',
}
```

### search_key_type

| 类型 | 含义 | 场景 |
|------|------|------|
| `exact` | search_key在原文件中存在 | 批注scope、删除文本、修改中被替换文本 |
| `before` | search_key是插入点前文本 | 插入修订，用前文定位 |
| `after` | search_key是插入点后文本 | 插入修订，用后文定位（备选） |
| `scope_position` | 用批注所在段落文本定位 | 空位置批注 |
| `none` | 无搜索键 | 无法定位 |

## 第二步：原文件定位

通过Word COM打开原文件，搜索定位，获取页码行号和原文内容。

### 搜索策略（find_text_with_context）

1. 有text_before → 先搜text_before，在其后搜search_key
2. 有text_after → 先搜text_after，在其前搜search_key
3. 都失败 → 全文搜search_key
4. 搜索失败 → 自动缩短前缀/后缀重试

上下文搜索解决短文本（如"租期"）多处匹配的问题。

### 原文内容构建

| 类型 | 原文内容 |
|------|---------|
| 批注（单段落） | 所在句子，scope部分标红 |
| 批注（跨段落） | 句子边界，scope部分标红 |
| 插入（段内） | 前一句 + 插入(红) + 后一句 |
| 插入（整段） | 前一段 + 插入(红) + 后一段 |
| 删除（句内部分） | 整句，删除部分标红 |
| 删除（整句/段） | 前一句 + 删除(红) + 后一句 |
| 修改 | 同句内删除逻辑 |

### 页码行号

`Range.Information(3)` = 页码，`Range.Information(10)` = 行号。

## 第三步：生成Excel

5列：序号、部门/企业、原文位置、原文内容（标红部分）、修改建议。

部分标红：`CellRichText` + `TextBlock` + `InlineFont`，拆为before(黑)+highlight(红)+after(黑)。

## 格式兼容

- .doc → Word COM SaveAs转.docx
- `DispatchEx`创建独立Word实例，避免COM引用丢失
- `pythoncom.CoInitialize()` / `CoUninitialize()` 管理线程
