# .st 指令解析与生成

import re
from config import ALIAS_TO_CANONICAL, CANONICAL_TO_EXPORT, calculate_db, get_sorted_aliases


def parse_st(text):
    """解析 .st 指令字符串，返回 {规范属性名: 值字符串} 字典。"""
    text = text.strip()
    if not text:
        return {}

    # 去除 .st / st 前缀
    if text.lower().startswith('.st'):
        text = text[3:]
    elif text.lower().startswith('st '):
        text = text[3:]
    elif text.lower().startswith('st'):
        text = text[2:]
    text = text.strip()

    results = {}        # canonical_name -> str value (int during intermediate processing)
    consumed = set()    # 已消费的字符位置

    sorted_aliases = get_sorted_aliases()

    # 第一遍：匹配已知别名
    i = 0
    n = len(text)
    while i < n:
        matched = False
        for alias, canonical in sorted_aliases:
            if text.startswith(alias, i):
                j = i + len(alias)
                # 读取数字
                num_str = ''
                while j < n and text[j].isdigit():
                    num_str += text[j]
                    j += 1
                if num_str:
                    results[canonical] = int(num_str)
                    for pos in range(i, j):
                        consumed.add(pos)
                    i = j
                    matched = True
                    break
        if not matched:
            i += 1

    # 第二遍：识别自定义属性（未被消费的中文+数字）
    pattern = re.compile(r'([\u4e00-\u9fff]+)(\d+)')
    for m in pattern.finditer(text):
        start, end = m.start(), m.end()
        # 检查是否与已消费区域重叠
        if any(pos in consumed for pos in range(start, end)):
            continue
        name = m.group(1)
        if name not in ALIAS_TO_CANONICAL and name not in results:
            results[name] = int(m.group(2))
            for pos in range(start, end):
                consumed.add(pos)

    # 后处理：db、HP/MP
    str_val = results.get('力量', 0)
    siz_val = results.get('体型', 0)
    if '力量' in results and '体型' in results:
        results['db'] = calculate_db(str_val, siz_val)
    elif 'db' not in results:
        results['db'] = '0'

    # HP 公式：HP = (体质 + 体型) / 10，向下取整
    con_val = results.get('体质', 0)
    if '体质' in results and '体型' in results:
        hp = (con_val + siz_val) // 10
        results['HP'] = f'{hp}/{hp}'
    elif 'HP' in results:
        hp = results['HP']
        results['HP'] = f'{hp}/{hp}'

    if '魔法值' in results:
        mp = results['魔法值']
        results['魔法值'] = f'{mp}/{mp}'

    # 将 db 转为字符串（如果还是 int 或者已经是通过 calculate_db 得到的字符串）
    # calculate_db 返回字符串，所以 db 已经是 str
    # 但其他属性还是 int，需要转为 str
    final_results = {}
    for k, v in results.items():
        final_results[k] = str(v)

    return final_results


def generate_st(attributes, for_export=True):
    """将属性字典生成为 .st 指令字符串。
    attributes: {规范名: 值字符串} 或 [(规范名, 值字符串), ...] 列表。
    """
    if isinstance(attributes, dict):
        items = list(attributes.items())
    else:
        items = list(attributes)

    parts = ['.st']
    for name, value in items:
        if name == 'db':
            continue  # db 由力量+体型自动计算，不导出
        alias = CANONICAL_TO_EXPORT.get(name, name)
        # 提取数值：HP/MP 格式 "10/10" 取最大值；db 格式 "+1d4" 直接跳过
        val_str = str(value)
        if '/' in val_str:
            # "10/10" → 取后半部分（最大值）
            parts_val = val_str.split('/')[-1]
        else:
            parts_val = val_str
        # 清理非数字字符（如 db 的 +1d4 不应出现因为 db 已跳过）
        try:
            int(parts_val)
            parts.append(f'{alias}{parts_val}')
        except ValueError:
            # 非纯数字的值跳过（如 db 值）
            pass

    return ''.join(parts)


def parse_st_to_list(text):
    """解析 .st 并返回 [(name, value, category), ...] 有序列表。
    用于导入到编辑界面。
    """
    results = parse_st(text)
    from config import BASE_ATTRS, BASE_ATTR_ORDER

    attr_list = []

    # 按 BASE_ATTR_ORDER 先排基础属性
    for name in BASE_ATTR_ORDER:
        if name in results:
            attr_list.append({
                'name': name,
                'value': results[name],
                'category': '基础属性'
            })

    # 再排其他属性（技能/自定义）
    for name, value in results.items():
        if name not in BASE_ATTRS:
            category = '技能' if name in ALIAS_TO_CANONICAL.values() else '自定义'
            attr_list.append({
                'name': name,
                'value': value,
                'category': category
            })

    return attr_list
