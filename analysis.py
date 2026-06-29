import pandas as pd
from docx import Document
import re
from collections import Counter
import json

excel_data = {
    '证券公司': ['平安证券', '中信证券', '光大证券', '广发证券', '中国银行证券', '东方财富证券', '国泰海通证券', '国信证券'],
    '评分': [4.7, 4.6, 3.8, 4.2, 4.6, 4.7, 4.7, 4.8],
    '下载次数(万)': [3178, 3247, 54, 2872, 2135, 4265, 2898, 3142],
    '评论数': [5062, 1110, 5, 54, 990, 1327, 212, 10000]
}
df = pd.DataFrame(excel_data)

def extract_comments(doc_path):
    doc = Document(doc_path)
    comments = []
    current_comment = ''
    for p in doc.paragraphs:
        text = p.text.strip()
        if not text:
            continue
        if re.match(r'^\d+\.', text):
            if current_comment:
                comments.append(current_comment.strip())
            current_comment = ''
        elif re.match(r'^\d{4}/\d{2}/\d{2}', text) or '来自' in text or '点赞' in text:
            continue
        else:
            current_comment += text + ' '
    if current_comment:
        comments.append(current_comment.strip())
    return comments

pingan_positive = extract_comments('平安证券好评.docx')
pingan_negative = extract_comments('平安证券差评.docx')
citic_positive = extract_comments('中信证券好评.docx')
citic_negative = extract_comments('中信证券差评.docx')

print(f"平安证券好评数: {len(pingan_positive)}")
print(f"平安证券差评数: {len(pingan_negative)}")
print(f"中信证券好评数: {len(citic_positive)}")
print(f"中信证券差评数: {len(citic_negative)}")

positive_keywords = ['好用', '便捷', '高效', '流畅', '清晰', '简单', '方便', '专业', '稳定', '快速', '安全', '靠谱', '推荐', '满意', '不错', '功能强', '界面好', '客服好']
negative_keywords = ['卡顿', '卡', '慢', '广告', '捆绑', '收费', '贵', '佣金高', '难用', '闪退', '问题', '投诉', '骗子', '坑', '垃圾', '卸载', '不好用', '功能少']
feature_keywords = {
    '开户': ['开户', '注册', '审核'],
    '界面': ['界面', 'UI', '页面', '布局'],
    '功能': ['功能', '工具', '指标', '选股'],
    '客服': ['客服', '服务', '态度'],
    '佣金': ['佣金', '费率', '收费'],
    '速度': ['卡顿', '流畅', '速度', '慢', '卡'],
    '广告': ['广告', '推销', '捆绑'],
    '行情': ['行情', '数据', '刷新'],
    '理财': ['理财', '基金', '产品'],
    '交易': ['交易', '买卖', '下单']
}

def count_keywords(comments, keywords):
    count = 0
    for comment in comments:
        for kw in keywords:
            if kw in comment:
                count += 1
                break
    return count

def analyze_feature_keywords(comments, feature_dict):
    result = {}
    for feature, keywords in feature_dict.items():
        count = 0
        for comment in comments:
            for kw in keywords:
                if kw in comment:
                    count += 1
                    break
        result[feature] = count
    return result

pingan_pos_features = analyze_feature_keywords(pingan_positive, feature_keywords)
pingan_neg_features = analyze_feature_keywords(pingan_negative, feature_keywords)
citic_pos_features = analyze_feature_keywords(citic_positive, feature_keywords)
citic_neg_features = analyze_feature_keywords(citic_negative, feature_keywords)

pingan_pos_kw_count = count_keywords(pingan_positive, positive_keywords)
pingan_neg_kw_count = count_keywords(pingan_negative, negative_keywords)
citic_pos_kw_count = count_keywords(citic_positive, positive_keywords)
citic_neg_kw_count = count_keywords(citic_negative, negative_keywords)

def extract_top_words(comments, top_n=15):
    all_text = ' '.join(comments)
    words = re.findall(r'[\u4e00-\u9fa5]{2,}', all_text)
    stop_words = ['软件', '证券', '股票', '理财', '基金', '平安', '中信', '这个', '不是', '没有', '什么', '怎么', '还是', '可以', '不能', '一个', '就是', '现在', '已经', '自己', '我们', '他们', '你们', '这样', '这样的', '觉得', '认为', '应该', '需要', '可能', '非常', '比较', '还是', '如果', '但是', '因为', '所以', '虽然', '不过', '其实', '只是', '而且', '还有', '或者', '以及', '等等', '一些', '有点', '很多', '比较', '特别', '相当', '一直', '经常', '总是', '有时候', '有时候会', '一直以来', '一直用', '用过', '用过的', '用过很多', '用过几个', '用过之后', '用了', '用了很久', '用了几年', '用了一段时间', '用了之后', '使用', '使用过', '使用体验', '使用感受', '使用起来', '感觉', '体验', '感受', '觉得', '认为', '个人觉得', '个人认为', '总体来说', '总的来说', '整体来说', '整体感觉', '整体体验', '整体评价', '整体效果', '整体表现', '总体评价', '总体效果', '总体表现', '总的评价', '总的效果', '总的表现']
    filtered_words = [w for w in words if w not in stop_words]
    counter = Counter(filtered_words)
    return counter.most_common(top_n)

pingan_pos_top_words = extract_top_words(pingan_positive)
pingan_neg_top_words = extract_top_words(pingan_negative)
citic_pos_top_words = extract_top_words(citic_positive)
citic_neg_top_words = extract_top_words(citic_negative)

analysis_result = {
    'excel_data': df.to_dict('records'),
    'pingan': {
        'positive_count': len(pingan_positive),
        'negative_count': len(pingan_negative),
        'positive_keyword_count': pingan_pos_kw_count,
        'negative_keyword_count': pingan_neg_kw_count,
        'feature_analysis': {
            'positive': pingan_pos_features,
            'negative': pingan_neg_features
        },
        'top_words': {
            'positive': [{'word': w, 'count': c} for w, c in pingan_pos_top_words],
            'negative': [{'word': w, 'count': c} for w, c in pingan_neg_top_words]
        }
    },
    'citic': {
        'positive_count': len(citic_positive),
        'negative_count': len(citic_negative),
        'positive_keyword_count': citic_pos_kw_count,
        'negative_keyword_count': citic_neg_kw_count,
        'feature_analysis': {
            'positive': citic_pos_features,
            'negative': citic_neg_features
        },
        'top_words': {
            'positive': [{'word': w, 'count': c} for w, c in citic_pos_top_words],
            'negative': [{'word': w, 'count': c} for w, c in citic_neg_top_words]
        }
    }
}

with open('analysis_result.json', 'w', encoding='utf-8') as f:
    json.dump(analysis_result, f, ensure_ascii=False, indent=2)

print("数据分析完成，结果已保存到 analysis_result.json")