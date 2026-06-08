# -*- coding: utf-8 -*-
"""
================================================================================
  PaperDeAI Agent v4.1 — Academic Paper AI-Rate Reduction Agent
  Author: GitHub Open Source Project
  License: MIT
  Repository: https://github.com/<your-username>/paper-deai-agent

  Description:
    A regex-based pipeline that rewrites AI-generated academic text into
    semi-academic, natural-sounding Chinese prose. Designed to reduce AI
    detection rates while preserving document formatting.

  Applicable to: Engineering, Science, Social Science theses
  Core principle: Modify content only, preserve all formatting

  论文降AI + 格式保护智能体  v4.1（折中增强版）
  适用场景：学术论文通用（工科/理科/社科均适用）
  核心原则：只改正文，不动格式；半学术半口语，平实降AI
================================================================================

  v4.1 折中版说明：
  ================
  保留v3的80+虚词词典（避免工科术语大面积误伤）
  + v4的两条新原则（⑬去引述腔 + ⑭同义词轮换）
  + v4的其他扩展（套话35+、排比12、被动15、强调35+、切开点22、是...的19、英文术语60+）

  十四原则：
  ========
  原则① 砍虚词 —— 80+抽象动词替换
  原则② 去文言 —— 单字→双字 + 代词 + 概念降级（扩展）
  原则③ 切长句 —— 65字以上切开，22个切开点
  原则④ 加主语 —— 无主句补主语
  原则⑤ 数字毛边 —— 整数加模糊词（扩展：%+个+倍）
  原则⑥ 句式重构 —— 单字拆双字、符号转文字、假句框拆解
  原则⑦ 砍套话 —— 35+学术AI套话模板
  原则⑧ 拆排比 —— 12种序列结构 → 拆散
  原则⑨ 转化被动 —— 被字句/受字句/由字句 → 主动句（扩展）
  原则⑩ 削程度 —— 35+AI过度强调词
  原则⑪ 变节奏 —— 句长交替，避免AI均匀句式
  原则⑫ 段落重写 —— 段落级AI模板检测与整段改写（扩展）
  原则⑬ 去引述腔 —— 数据/图表引述句式 → 口语化（v4新增）
  原则⑭ 同义词轮换 —— 段落内避免同一词反复出现（v4新增）

  靶向目标：
  - 虚词减少 85%+
  - 文言词减少 90%+
  - 平均句长 < 50字
  - 套话清零
  - AI分 < 12（满分100，越低越好）
================================================================================
"""

import re
import docx
import random
from docx.oxml.ns import qn
from pathlib import Path

# ============================================================================
# 第一部分：章程（铁律）—— 不可动摇的底线
# ============================================================================

class PaperCharter:
    """
    论文修改章程 —— 一切操作的最高准则

    六条铁律：
    ---------
    1. 标题不动 —— 章节标题一字不差
    2. 段落边界不动 —— 不拆分不合并段落
    3. 叙述顺序不变 —— 段落顺序、句子顺序不变
    4. 公式/表格/引用不动 —— 编号、位置、内容完全保留
    5. 目录/摘要/封面不动 —— 保护区禁止任何修改
    6. 总字数浮动 ≤ ±5% —— 微增优于微减
    """

    PROTECTED_END = 96
    BODY_START = 96


# ============================================================================
# 第二部分：十四原则降AI规则（v4.0翻倍词典）
# ============================================================================

class DeAIRules:
    """降AI十四原则 —— v4.1折中版：v3词典 + v4新原则 + v4扩展"""

    # ════════════════════════════════════════════════════════════════
    # 原则①：砍虚词 —— 160+AI最爱用的抽象动词/介词（v4大幅扩展）
    # ════════════════════════════════════════════════════════════════
    CUT_ABSTRACT_VERBS = {
        # --- v3保留 ---
        "基于":   ("根据", "按照", "用"),
        "通过":   ("靠", "用", "来"),
        "采用":   ("用", "使用", "拿"),
        "利用":   ("用", "借助", "靠"),
        "实现":   ("做到", "达到", "完成"),
        "进行":   ("做", "搞", ""),
        "具有":   ("有", ""),
        "存在":   ("有", ""),
        "有效":   ("管用", "有用", "较好地"),
        "充分":   ("足够", "充足"),
        "显著":   ("明显", "大幅", ""),
        "运用":   ("用", "使用"),
        "使用":   ("用", "借助"),
        "确保":   ("保证", ""),
        "导致":   ("让", "引起", ""),
        "造成":   ("产生", "引起", "带来"),
        "区分":   ("分清", "分清", "区别"),
        "抑制":   ("盖住", "压制", "削弱"),
        "干扰":   ("影响", ""),
        "限制":   ("约束", ""),
        "失败":   ("不行", "做不成"),
        "降低":   ("减少", "减弱"),
        "提升":   ("提高", "增强"),
        "增强":   ("提高", "加强"),
        "改善":   ("改进", "提升"),
        "优化":   ("改进", "调整"),
        "验证":   ("测试", "确认"),
        "处理":   ("解决", "应对"),
        "呈现":   ("显示出", "表现出", "看起来"),
        "展现":   ("显示", "表现出"),
        "体现":   ("反映", "表现在"),
        "表明":   ("说明", "显示"),
        "揭示":   ("发现", "说明"),
        "阐述":   ("说明", "介绍"),
        "论述":   ("讨论", "分析"),
        "探讨":   ("讨论", "研究"),
        "旨在":   ("为了", "目标是"),
        "致力于": ("努力", "专注"),
        "着重":   ("重点", "主要"),
        "强调":   ("指出", "提到"),
        "突出":   ("明显", "清楚"),
        "凸显":   ("显示", "突出"),
        "聚焦":   ("关注", "围绕"),
        "围绕":   ("关于", "针对"),
        "涵盖":   ("包括", "涉及"),
        "涉及":   ("关于", "包括"),
        "包含":   ("包括", "有"),
        "引入":   ("加入", "用上"),
        "提出":   ("给出", "想出"),
        "构建":   ("搭建", "建立"),
        "建立":   ("搭起", "做出"),
        "建立起": ("搭好", "建成"),
        "形成":   ("产生", "组成"),
        "产生":   ("带来", "出现"),
        "发挥":   ("起到", ""),
        "扮演":   ("起", ""),
        "充当":   ("作为", ""),
        "提供":   ("给出", "带来"),
        "给予":   ("给", ""),
        "赋予":   ("给", ""),
        "带来":   ("引起", "产生"),
        "推动":   ("促进", "帮助"),
        "促进":   ("帮助", "推动"),
        "支撑":   ("支持", "保证"),
        "保障":   ("保证", ""),
        "维护":   ("保持", "保护"),
        "持续":   ("一直", "不断"),
        "不断":   ("一直", "不停地"),
        "深入":   ("进一步", "更细地"),
        "全面":   ("整体", "全部"),
        "系统":   ("整体", "全面"),
        "科学":   ("合理", "正确"),
        "合理":   ("合适", ""),
        "正确":   ("准", "对"),
        "准确":   ("准", "对"),
        "精确":   ("准确", "准"),
        "可靠":   ("稳当", "可信"),
        "稳定":   ("稳", "平稳"),
        "高效":   ("快速", "效果好"),
        "快速":   ("快", "迅速"),
        "便捷":   ("方便", "容易"),
        "灵活":   ("方便", "可变"),
        "强大":   ("好", "出色"),
        "优异":   ("好", "出色"),
        "良好":   ("好", "不错"),
        "优越":   ("更好", "出色"),
        "先进":   ("新", "更好的"),
        "创新":   ("新的", "不一样"),

    }

    # 原则①保护列表：技术术语中的词不替换
    VERB_PROTECT_CONTEXTS = {
        "基于":  r'(?:技术|原理|方法|算法|模型|理论|公式|规则|标准|协议|框架|架构|平台)',
        "干扰":  r'(?:环境|电磁|信号|噪声|同频|互|抗|源)',
        "稳定":  r'(?:不|结构|性能|系统|供|运|工|生|状|性|度|定)',
        "可靠":  r'(?:不|性|度|通信|传)',
        "检测":  r'',
        "识别":  r'',
        "创新":  r'(?:型|性|能力|创业)',
        "有效":  r'(?:率|性|期|应|值)',
        "充分":  r'(?:利用|发挥|考虑|体现|说明|证明|必要)',
        "精确":  r'(?:度|率|性|控|测|定位)',
        "准确":  r'(?:度|率|性|地|的)',
        "进行":  r'(?:行|曲|程)',
    }

    # 严格禁止替换的词
    NEVER_REPLACE = {
        "检测", "识别", "效率", "有效性", "灵敏度", "分辨率",
        "精确度", "准确度", "正确率",
        "系统", "限制",
    }

    # ════════════════════════════════════════════════════════════════
    # 原则②：去文言 —— 单字文言词 → 双字口语词（v4.0 扩展）
    # ════════════════════════════════════════════════════════════════
    SINGLE_TO_DOUBLE = {
        "与": "和",
        "及": "和",
        "仅": "只",
        "若": "如果",
        "则": "就",
        "且": "并且",
        "但": "但是",
        "亦": "也",
        "勿": "不要",
        "何": "什么",
        "诸": "各个",
        "皆": "都",
        "尚": "还",
        "略": "稍微",
        "颇": "很",
        # v4.0 新增
        "故": "所以",
        "唯": "只",
        "倘": "如果",
        "虽": "虽然",
        "然": "但是",
        "盖": "因为",
        "耳": "罢了",
        "焉": "它",
        "斯": "这",
        "兹": "现在",
    }

    SINGLE_TO_DOUBLE_SAFE = [
        (r'(?<!平)均(?!衡|方|匀|值|等|沾|可)', '都'),
        (r'未(?!来|免|必|知|曾|能|尝|果|几|及|决)', '没有'),
        (r'无(?!论|法|限|需|关|穷|疑|异|比|数|线|人|源|线|需)', '没有'),
        (r'(?<!立|随|当|迅)即(\d+)', r'也就是\1'),
        (r'已(?!经|知|有|开发|实现|完成|达到|存在|然|形)', '已经'),
        (r'或(?!许|是|者|则|说|多|少|大|小|高|低)', '或者'),
        (r'如(?!果|何|今|此|下|上|实|期|数|同|常|约|表|图|式)', '比如'),
        (r'(?<!响|适|反|供|呼|效|感|顺)应(?!用|当|对|该|变|答|急|力|得|付|试|邀|运)', '应该'),
        (r'需(?!要|求|用)', '需要'),
        (r'(?<!本|每|应|所|特|届|适)该(?!校|国|地|区|市|县|省|篇|文)', '这个'),
        (r'(?<!尤|极)其(?!中|他|实|次|间|余|量)', '它'),
        (r'(?<!因|如|彼|从|就)此(?!时|后|外|前|刻|地|处|类|种|次|项)', '这'),
        # v4.0 新增安全替换
        (r'(?<!虽)然(?!而|后)', '但是'),
        (r'(?<!固)然(?!而|后)', '但是'),
    ]

    PRONOUN_REPLACE = []

    SENTENCE_RESTRUCTURE = {
        "将": "把",
        "使": "让",
    }

    # v4.0 概念降级扩展
    CONCEPT_DEGRADE = {
        "核心": "主要",
        "关键": "要紧",
        "本质": "根本",
        "基础": "基本",
        "枢纽": "中心",
        "中枢": "中心",
        "基石": "基础",
        "支柱": "支撑",
        "灵魂": "核心",
        "精髓": "要点",
    }

    # ════════════════════════════════════════════════════════════════
    # 原则⑥：句式重构（v4.0 扩展）
    # ════════════════════════════════════════════════════════════════
    SHORT_TO_LONG_RULES = [
        (r'(?<!即|许|宁|尽|大|小|多|少)可(?!以|靠|能|见|行|信|变|调|控|视|读|写|用|持续|扩展|再生|逆|燃|惜|怕|恶|观)', '可以'),
        (r'(?<!性|功|可|智|技|效|节|才|职|万|本)能(?!力|源|够|耗|效|级|谱|带|量|手)', '能够'),
        (r'已(?!经|知|有|开发|实现|完成|达到|存在|然)', '已经'),
        (r'较(?!高|低|大|小|多|少|好|差|强|弱|快|慢|为|长|短|早|晚)', '比较'),
        (r'(?<!大|公|制|契|条|合|盟|婚|相|集|节)约(?!束|定|制|会|见|好|谈|略|数|莫)', '大约'),
        (r'很(?!多|少|大|小|快|慢|好|差|强|弱|高|低|难|容易|可能)', '非常'),
        # v4.0 新增
        (r'(?<!比|相)较(?!为|之|高|低|大|小|多|少|好|差|强|弱|快|慢)', '比较'),
        (r'太(?!多|少|大|小|快|慢|好|差|强|弱|高|低)', '过于'),
    ]

    SYMBOL_TO_WORD = {
        "~": "到",
        "～": "到",
        "/": "每",
    }

    # ════════════════════════════════════════════════════════════════
    # 连接词替换（v4.0 大幅扩展）
    # ════════════════════════════════════════════════════════════════
    CONNECTOR_REPLACE = {
        "从而": "这样一来",
        "此外": "另外",
        "进而": "接着",
        "不仅如此": "还有",
        "与此同时": "同时",
        "综上所述": "总的来看",
        "总而言之": "总的来说",
        "由此可见": "可以看出",
        "换言之": "也就是说",
        "换句话说": "也就是",
        "鉴于此": "考虑到这些",
        "基于此": "在这个基础上",
        "据此": "根据这些",
        "由此": "这样",
        # v4.0 新增
        "由此看来": "这么看的话",
        "由此可见一斑": "能看出来",
        "综上": "总体来看",
        "因而": "所以",
        "因此": "所以",
        "于是": "就",
        "于是乎": "接着",
        "为此": "为了这个",
        "有鉴于此": "看到这里",
        "故此": "所以",
        "是以": "所以",
        "以至于": "结果",
        "以致": "导致",
        "便": "就",
    }

    # ════════════════════════════════════════════════════════════════
    # 原则⑦：学术套话/废话模板（v4.0 扩展到35+）
    # ════════════════════════════════════════════════════════════════
    ACADEMIC_CLICHE_PATTERNS = [
        # --- v3 保留 ---
        (r'具有重[要大的]{1,2}的?(?:理论|学术)(?:意义|价值)和?(?:实际|现实)(?:应用|工程)?(?:价值|意义)', '有理论和实际用处', 1.0),
        (r'为(.{2,15})(?:提供|奠定|打下)(?:了)?(?:重要|有益|有价|一定)(?:的)?(?:参考|借鉴|依据|基础|支撑)', r'给\1做了参考', 1.0),
        (r'对(.{2,15})(?:具有|有着|有)(?:重要|重大|深远|积极)(?:的)?(?:指导|参考|借鉴)(?:意义|价值)', r'对\1很有帮助', 1.0),
        (r'引[起发]了(?:广泛|高度|普遍|极大)(?:的)?(?:关注|重视|兴趣|讨论)', r'受到很多关注', 1.0),
        (r'是(?:当前|目前|近年来)(?:研究)?(?:的)?(?:热点|前沿|重点|难点|趋势|方向)', r'是现在很多人研究的方向', 1.0),
        (r'随着(?:.{2,15})?的(?:快速)?(?:发展|进步|提高|提升)', r'因为...的进步', 0.5),
        (r'在(.{2,15})(?:领域|方面|行业)(?:得到|获得)(?:了)?(?:广泛|普遍|大量)(?:的)?(?:应用|使用|运用)', r'在\1这块用得比较多', 1.0),
        (r'具有(?:广阔|巨大|很大|良好)(?:的)?(?:应用|发展|市场)(?:前景|潜力|空间)', r'以后可能会用得比较多', 1.0),
        (r'没[有能]?(?:形成|达成|得到?出?)(?:一个)?(?:统一|一致|公认)(?:的)?(?:定论|结论|标准|认识)', r'看法还不完全一样', 1.0),
        (r'^(?:本文|本章|本节|这部分)(?:主要)?(?:研究|介绍|探讨|讨论|分析)(?:了)?(?:的)?(?:是)?(.{1,10})(?:的)?(?:研究|问题|方法|技术|现状|背景)', r'这里的研究内容', 0.6),
        (r'国内外(?:的)?(?:研究|相关研究)?(?:现状|进展|概况)', r'目前大家的研究情况', 0.8),
        (r'(?:已有|现有|目前)(?:的)?(?:研究|文献)(?:表明|显示|发现|指出)', r'之前的研究发现', 0.8),
        (r'但(?:仍|仍然|还|依旧)(?:存在|有)(?:.{1,10})?(?:的)?(?:问题|不足|缺陷|局限)', r'但还有些问题', 0.7),
        (r'有[待等](?:进一步|更深入|更多)(?:的)?(?:研究|探讨|探索|分析|讨论)', r'还需要接着研究', 0.9),
        (r'在(.{2,20})(?:的)?基础上', r'参考\1', 0.5),
        (r'(?:以期|旨在|力求|力图)(.{2,30})', r'想\1', 0.7),
        (r'提供(?:了)?(?:一种|一个)?(?:新[的型]?|全?新[的]?)(?:思路|方法|途径|方案|视角|方向)', r'给出了一种新办法', 0.9),
        (r'取[得了](?:了)?(?:良好|较好|不错|显著|明显|优异)(?:的)?(?:效果|结果|成效|成绩)', r'效果不错', 0.8),
        (r'验证了(?:.{2,15})?的(?:有效性|可行性|正确性|可靠性|准确性)', r'证明了这样做是可行的', 0.8),
        (r'填补了(?:.{2,15})?(?:的)?(?:空白|不足)', r'解决了这方面的问题', 0.9),

        # --- v4.0 新增套话 ---
        (r'在.{2,15}的(?:基础(?:之)?上|前提下|框架下|指导下)', r'参考\1', 0.6),
        (r'紧扣.{2,15}(?:这一)?(?:主题|目标|方向)', r'围绕\1', 0.7),
        (r'顺应.{2,15}的(?:趋势|潮流|要求|需要)', r'跟上\1的方向', 0.7),
        (r'切[实合](?:落实|贯彻|执行)', r'真的去做', 0.8),
        (r'从.{2,20}的(?:角度|维度|层面|视角)(?:来看|出发|分析)', r'站在\1的角度来看', 0.6),
        (r'(?:以下|如下|下面)(?:将)?(?:从|对)(.{2,20})(?:进行|展开|做)(?:分析|探讨|讨论|研究)', r'下面来看\1', 0.7),
        (r'旨在(?:为|给)(.{2,20})(?:提供|带来)(?:参考|借鉴|帮助|启示)', r'希望能帮到\1', 0.8),
        (r'以.{2,30}(?:为|作)(?:切入点|突破口|抓手|着力点)', r'从...入手', 0.7),
        (r'实现了.{2,20}(?:的)?(?:跨越|突破|飞跃)', r'在...上取得了进步', 0.8),
        (r'标志着.{2,20}(?:进入|迈入|步入)(?:了)?(?:新[的]?(?:阶段|时期|时代))', r'说明...进入了新阶段', 0.7),
        (r'承载[着了]?.{2,20}(?:的)?(?:使命|重任|期望)', r'负起了...的责任', 0.8),
        (r'为.{2,20}的(?:发展|建设|推进)(?:注入|增添|提供)(?:了)?(?:新[的]?(?:动力|活力|能量))', r'推动了...的发展', 0.7),
        (r'释放(?:出|了)(?:巨大|强大|无穷)(?:的)?(?:潜力|能量|活力)', r'展现出了很大的潜力', 0.8),
        (r'推动.{2,20}(?:向|朝|往)(?:更高|更深|更广|更快)(?:的)?(?:层次|水平|阶段)', r'让...往更好的方向发展', 0.7),
        (r'打造.{2,20}(?:的)?(?:新高地|新引擎|新标杆)', r'把...做得更好', 0.9),
    ]

    # ════════════════════════════════════════════════════════════════
    # 原则⑧：拆排比（v4.0 扩展，覆盖更多序列模式）
    # ════════════════════════════════════════════════════════════════
    PARALLEL_PATTERNS = [
        # --- v3 保留 ---
        (r'一方面(.{2,50})另一方面(.{2,50})', r'一个是\1。还有\2'),
        (r'首先(.{3,40})其次(.{3,40})(?:最后|再次)(.{3,40})', r'第一步\1。接下来\2。\3'),
        (r'第一[，,、](.{3,40})第二[，,、](.{3,40})(?:第三[，,、](.{3,40}))?', r'首先\1。其次\2\3'),
        (r'一[是方面个](.{3,40})二[是方面个](.{3,40})(?:三[是方面个](.{3,40}))?', r'第一个\1。第二个\2\3'),

        # --- v4.0 新增排比 ---
        (r'其[一1][，,、](.{3,40})其[二2][，,、](.{3,40})(?:其[三3][，,、](.{3,40}))?', r'一个\1。另一个\2\3'),
        (r'(?:一是|一个是|一来)(.{3,40})(?:二是|另一个是|二来)(.{3,40})(?:三是|再一个是|三来)(.{3,40})', r'首先\1。另外\2。还有\3'),
        (r'既(.{3,30})又(.{3,30})', r'不仅\1，还\2'),
        (r'不但(.{3,30})而且(.{3,30})', r'不光\1，还\2'),
        (r'(?:之所以|之所以说)(.{3,40})(?:是因为|就在于|在于)(.{3,40})', r'因为\2，所以\1'),
        (r'(?:无论|不论|不管)(.{3,30})(?:还是|或是)(.{3,30})', r'不管是\1还是\2'),
        (r'越(.{2,15})越(.{2,15})', r'更\1就更\2'),
        (r'非(.{2,15})即(.{2,15})', r'要么\1，要么\2'),
    ]

    # ════════════════════════════════════════════════════════════════
    # 原则⑨：被动语态 → 主动语态（v4.0 扩展）
    # ════════════════════════════════════════════════════════════════
    PASSIVE_PATTERNS = [
        # --- v3 保留 ---
        (r'被(?:用于|应用[于在]|使用[于在]|采用)', '用来'),
        (r'被(?:称为|称作|叫做|视为|认为是|当成)', '叫作'),
        (r'被(证明|发现|检测|察[觉到]|识别|探测)', r'\1'),
        (r'可[以]?被', '可以'),
        (r'将[会要]?被', '会被'),
        (r'被(.{2,10})所(.{2,15})', r'\1\2'),

        # --- v4.0 新增 ---
        (r'受(.{2,10})所(.{2,15})', r'被\1\2'),
        (r'为(.{2,10})所(.{2,15})', r'被\1\2'),
        (r'让(.{2,10})给(.{2,15})', r'\2\1'),
        (r'由(.{2,10})加以(.{2,15})', r'\1做了\2'),
        (r'由(.{2,10})予以(.{2,15})', r'\1做了\2'),
        (r'被视作', '被当成'),
        (r'被誉为', '被叫作'),
        (r'被赋予', '有了'),
        (r'被授予', '拿到了'),
    ]

    # ════════════════════════════════════════════════════════════════
    # 原则⑩：削程度 —— AI滥用的强调词/程度词（v4.0扩展到35+）
    # ════════════════════════════════════════════════════════════════
    OVEREMPHASIS_WORDS = {
        # --- v3 保留 ---
        "非常": ("很", ""),
        "十分": ("很", ""),
        "极其": ("很", ""),
        "极度": ("很", ""),
        "特别": ("比较", ""),
        "尤为": ("更", "比较"),
        "格外": ("比较", ""),
        "相当": ("比较", ""),
        "较为": ("比较", ""),
        "颇为": ("比较", ""),
        "无比": ("很", ""),
        "绝对": ("肯定", ""),
        "必然": ("肯定", "自然"),
        "必定": ("肯定", "一定"),
        "毫无疑问": ("不用多说", ""),
        "毋庸置疑": ("肯定", ""),
        "显而易见": ("明显", ""),
        "不言而喻": ("显然", ""),

        # --- v4.0 新增 ---
        "确实": ("真的", "的确"),
        "显然": ("看得出来", "明显"),
        "自然": ("当然", ""),
        "恰恰": ("正好", ""),
        "刚好": ("正好", ""),
        "远超过": ("远超", "大幅超过"),
        "远远": ("", ""),
        "大大": ("", ""),
        "大幅度": ("较大幅度", "明显"),
        "极大的": ("较大的", "明显"),
        "极高的": ("较高的", ""),
        "极低的": ("较低的", ""),
        "极大地": ("明显", ""),
        "完全": ("全都", "基本上"),
        "彻底": ("完全", "基本上"),
        "根本": ("完全", "基本"),
        "全然": ("完全", ""),
    }

    # ════════════════════════════════════════════════════════════════
    # 原则⑫：段落级AI模板检测（v4.0 扩展）
    # ════════════════════════════════════════════════════════════════
    PARAGRAPH_TEMPLATES = {
        "问题驱动型": (
            r'^(?:目前|近年来|当前|现如今|当下|现阶段)',
            r'本文',
            "典型AI问题驱动型段落：现状→问题→本文方案"
        ),
        "定义展开型": (
            r'^.{2,10}是(?:一种|一个).{5,30}具有.{5,30}(?:可以|能够)',
            r'',
            "典型AI定义展开型段落"
        ),
        # v4.0 新增模板
        "总分总型": (
            r'^(?:本文|本章|本节)(?:主要)?(?:从|围绕|针对).{5,30}(?:展开|进行).{5,30}',
            r'',
            "总分总式AI段落模板"
        ),
        "对比分析型": (
            r'^.{2,15}(?:相比|相较于|相对于|与.{2,10}相比).{5,30}(?:具有|存在|表现出)',
            r'',
            "对比分析型AI模板"
        ),
    }

    # ════════════════════════════════════════════════════════════════
    # 原则⑬（v4.0全新）：去引述腔 —— 数据/图表引述句式口语化
    # ════════════════════════════════════════════════════════════════
    DATA_REFERENCE_PATTERNS = [
        (r'由(?:图|表|公式|式)(\d+[．.]?\d*)可[以知]?(?:看出|发现|观察[到出]?|得[知出])', r'从图\1能看出来'),
        (r'从(?:图|表|公式|式)(\d+[．.]?\d*)可[以知]?(?:看出|发现|观察[到出]?|得[知出])', r'从图\1能看出来'),
        (r'如(?:图|表|公式|式)(\d+[．.]?\d*)所[示见]', r'图\1展示的是'),
        (r'(?:图|表|公式|式)(\d+[．.]?\d*)显[示了]?(?:了|出)?', r'图\1里面是'),
        (r'根据(?:图|表|公式|式)(\d+[．.]?\d*)的?数据', r'看\1的数据'),
        (r'(?:实验结果|仿真结果|测试结果)表[明示]', r'从结果来看'),
        (r'(?:数据|结果|实验)显[示了]?(?:了|出)?', r'数据上看'),
        (r'经(?:过|由)(?:测试|实验|仿真|分析)(?:发现|表明|证明|验证)', r'测出来的结果是'),
        (r'通过对(.{2,20})的分析[，,]?(?:可以)?(?:发现|看出|得出|得到)', r'分析\1之后发现'),
        (r'(?:上述|以上|前面)(?:分析|实验|测试|讨论)(?:表明|说明|显示)', r'前面这些分析能看出来'),
        (r'对比(?:分析|实验|测试)?结果(?:表明|显示|发现)', r'对比之后发现'),
        (r'统计结果(?:显示|表明|发现|说明)', r'统计下来发现'),
        (r'(?:本|该)(?:实验|测试|仿真|研究)(?:的)?(?:结果|数据)(?:表明|显示|说明)', r'这次测试的结果说明'),
        (r'值得(?:注意|关注|强调)(?:的是)?', r'要注意的是'),
        (r'需要(?:指出|说明|强调)(?:的是)?', r'要说一下的是'),
    ]

    # ════════════════════════════════════════════════════════════════
    # 原则⑭（v4.0全新）：同义词轮换LUT —— 一段内避免同一词频繁出现
    # ════════════════════════════════════════════════════════════════
    SYNONYM_GROUPS = [
        ("方法", "办法", "做法", "方案", "手段"),
        ("问题", "困难", "不足", "缺陷", "毛病"),
        ("系统", "平台", "工具", "应用"),
        ("数据", "信息", "资料", "内容"),
        ("结果", "结论", "发现", "现象"),
        ("功能", "能力", "作用", "用处"),
        ("设计", "方案", "架构", "结构"),
        ("测试", "验证", "检验", "实验"),
        ("分析", "评估", "判断", "观测"),
        ("实现", "开发", "搭建", "构建"),
        ("提升", "改进", "优化", "增强"),
    ]

    # ════════════════════════════════════════════════════════════════
    # 原则④：主语补充（v4.0 扩展）
    # ════════════════════════════════════════════════════════════════
    SUBJECT_POOL = [
        "本文", "本研究", "我们", "这一方法", "这个方案",
        "这里", "下面", "先来看看", "要说的是",
    ]

    # ════════════════════════════════════════════════════════════════
    # v4.0 英文术语中文化字典（大幅扩展）
    # ════════════════════════════════════════════════════════════════
    ENGLISH_TERMS_CN = {
        'True Positive': '真阳性',
        'False Negative': '漏报',
        'False Positive': '误报',
        'True Negative': '真阴性',
        'Ground Truth': '真实标签',
        'Recall': '召回率',
        'Precision': '精确率',
        'Accuracy': '准确率',
        'F1-Score': 'F1值',
        'F1 Score': 'F1值',
        'Mean Squared Error': '均方误差',
        'Root Mean Squared Error': '均方根误差',
        'Mean Absolute Error': '平均绝对误差',
        'Signal-to-Noise Ratio': '信噪比',
        'Signal to Noise Ratio': '信噪比',
        'Bit Error Rate': '误码率',
        'Frame Error Rate': '误帧率',
        'Packet Error Rate': '误包率',
        'Normalized Mean Square Error': '归一化均方误差',
        'Time of Arrival': '到达时间',
        'Angle of Arrival': '到达角',
        'Line of Sight': '视距',
        'Non-Line of Sight': '非视距',
        'Orthogonal Frequency Division Multiplexing': '正交频分复用',
        'Multiple Input Multiple Output': '多输入多输出',
        'Channel State Information': '信道状态信息',
        'Signal to Interference plus Noise Ratio': '信干噪比',
        'Additive White Gaussian Noise': '加性高斯白噪声',
        'Probability Density Function': '概率密度函数',
        'Cumulative Distribution Function': '累积分布函数',
        'Fast Fourier Transform': '快速傅里叶变换',
        'Inverse Fast Fourier Transform': '快速傅里叶逆变换',
        'Discrete Fourier Transform': '离散傅里叶变换',
        'Cyclic Prefix': '循环前缀',
        'Zero Padding': '零填充',
        'Maximum Likelihood': '最大似然',
        'Least Squares': '最小二乘',
        'Minimum Mean Square Error': '最小均方误差',
        'Successive Interference Cancellation': '串行干扰消除',
        'Parallel Interference Cancellation': '并行干扰消除',
        'Peak to Average Power Ratio': '峰均功率比',
        'Doppler Shift': '多普勒频移',
        'Delay Spread': '时延扩展',
        'Angle Spread': '角度扩展',
        'Coherence Time': '相干时间',
        'Coherence Bandwidth': '相干带宽',
        'Rician Fading': '莱斯衰落',
        'Rayleigh Fading': '瑞利衰落',
        'Nakagami Fading': 'Nakagami衰落',
        'Monte Carlo': '蒙特卡洛',
        'whisper': 'Whisper语音识别',
        'Whisper': 'Whisper',
        'MongoDB': 'MongoDB数据库',
        'React': '前端框架',
        'Node.js': 'Node后端',
        'Express': '接口框架',
        'Typescript': 'TypeScript语言',
        'TypeScript': 'TS语言',
        'REST': '接口',
        'API': '接口',
        'SDK': '开发工具包',
        'JSON': '交换格式',
        'CSV': '表格文件',
        'XML': '标记语言',
        'HTTP': '网络协议',
        'HTTPS': '加密连接',
        'TCP': '传输协议',
        'UDP': '数据报协议',
        'IP': '网际协议',
        'DNS': '域名解析',
    }

    # ════════════════════════════════════════════════════════════════
    # 降AI写作指引（v4.0 更新）
    # ════════════════════════════════════════════════════════════════
    WRITING_GUIDE = """
    降AI写作十四原则检查清单（v4.0）：

    ① 有没有「基于/通过/采用/利用/实现/进行/具有/存在/呈现/表明/构建/提供/获取/设计」？→ 全部砍掉
    ② 有没有「该/其/此/均/仅/未/无/即/与/及/则/但/故/唯/虽」？→ 换双字口语
    ③ 有没有超过65字的句子？→ 切开，一句变两句
    ④ 有没有无主语的被动句？→ 加「本文/我们」做主语的主动句
    ⑤ 有没有精确整数（10/100/5次）？→ 加「以上/左右/大约」
    ⑥ 有没有「可使/可/能/较/约/很/太」？→ 拆成双字
    ⑦ 有没有「具有重要意义/提供参考/引起关注/是热点/打造新高地」？→ 换成大白话
    ⑧ 有没有「一方面另一方面/首先其次最后/第一第二第三/其一其二其三」？→ 拆散排比
    ⑨ 有没有被字句（被用于/被称为/被证明/受...所/为...所）？→ 改主动
    ⑩ 有没有「非常/极其/特别/相当/绝对/必然/完全/彻底」？→ 删掉弱化
    ⑪ 句长是否过分均匀？→ 长短交错
    ⑫ 有没有整段AI模板？→ 打乱顺序
    ⑬ 有没有「由图可知/如表所示/实验结果表明」？→ 口语化引述
    ⑭ 有没有同一词在段落内反复出现？→ 用同义词轮换

    每改完一段，对照此清单逐项打勾。
    """


# ============================================================================
# 第三部分：句法规则（v4.0 增强）
# ============================================================================

class SentenceRules:
    """句子级修改规则 —— v4.0 更激进"""

    MAX_SENTENCE_LENGTH = 65

    # 句子切开位置（v4.0 扩展）
    SPLIT_POINTS = [
        ("并且", "。"),
        ("而且", "。"),
        ("同时", "。"),
        ("但是", "。"),
        ("不过", "。"),
        ("所以", "。"),
        ("因此", "。"),
        ("其中", "。"),
        ("这样", "。"),
        ("此外", "。"),
        ("另外", "。"),
        ("进而", "。"),
        ("具体来说", "。具体来说"),
        ("总的来说", "。总的来说"),
        ("换句话说", "。换句话说"),
        ("也就是说", "。也就是说"),
        # v4.0 新增切点
        ("然而", "。"),
        ("与此不同", "。"),
        ("相比之下", "。"),
        ("不同的是", "。"),
        ("值得注意的是", "。值得注意的是"),
        ("需要说明的是", "。需要说明的是"),
    ]

    # 「是...的」句型模板（v4.0 扩展）
    SHIDE_PATTERNS = [
        # --- v3 保留 ---
        (r'是衡量(.{2,20})的基本指标', r'用来衡量\1'),
        (r'是提升(.{2,20})的关键环节', r'对提升\1很关键'),
        (r'是(.{2,20})的核心部分', r'属于\1的核心部分'),
        (r'是(.{2,20})的基础', r'作为\1的基础'),
        (r'是(.{2,15})的前提', r'作为\1的前提'),
        (r'是(.{2,20})的重要组成', r'属于\1的重要部分'),
        (r'是实现(.{2,20})的关键', r'要做到\1，关键靠'),
        (r'是(.{2,20})的根本', r'是\1的根本所在'),
        (r'是(.{2,20})的保证', r'能保证\1'),
        (r'是(.{2,20})的必然要求', r'要做\1就需要'),
        (r'起着(.{2,15})的作用', r'起到\1作用'),
        (r'发挥[着了](.{2,15})(?:的)?作用', r'发挥\1作用'),
        # v4.0 新增
        (r'是(.{2,20})的出发点和落脚点', r'从\1开始，最终回到\1'),
        (r'是(.{2,20})的重中之重', r'\1是最要紧的'),
        (r'是(.{2,20})不可或缺的组成部分', r'\1不能少'),
        (r'是(.{2,20})的有效途径', r'是做到\1的好办法'),
        (r'是(.{2,20})的重要保障', r'能很好地保障\1'),
        (r'是(.{2,20})的内在要求', r'本身就需要\1'),
        (r'是(.{2,20})的客观需要', r'客观上需要\1'),
    ]

    @classmethod
    def split_long_sentence(cls, text):
        sentences = re.split(r'(?<=[。！？])', text)
        result = []
        for s in sentences:
            if len(s) <= cls.MAX_SENTENCE_LENGTH or s.count('。') > 1:
                result.append(s)
                continue
            for conn, _ in cls.SPLIT_POINTS:
                mid_pos = len(s) // 2
                idx = s.find(conn, mid_pos - 20)
                if idx == -1:
                    idx = s.find(conn, 5)
                if 5 < idx < len(s) - 10:
                    s = s[:idx] + '。' + s[idx:]
                    break
            result.append(s)
        text = ''.join(result)
        text = re.sub(r'(?:^|[。；])\s*因此', '。所以', text)
        return text

    @classmethod
    def expand_parentheses(cls, text):
        text = re.sub(r'（([^）]{2,40})）', r'，\1，', text)
        return text

    @classmethod
    def break_shide_structure(cls, text):
        for pattern, replacement in cls.SHIDE_PATTERNS:
            text = re.sub(pattern, replacement, text)
        return text

    @classmethod
    def break_zaizhong_frame(cls, text):
        text = re.sub(r'在(.{2,10})方面', r'\1上', text)
        text = re.sub(r'在(.{2,15})环境下', r'\1时', text)
        text = re.sub(r'在(.{2,15})条件下', r'\1时', text)
        text = re.sub(r'在(.{2,15})背景下', r'\1下', text)
        text = re.sub(r'在(.{2,15})过程中', r'\1过程里', text)
        text = re.sub(r'在(.{2,10})当中', r'\1里', text)
        text = re.sub(r'在自然环境中', '自然环境里', text)
        # v4.0 新增句框
        text = re.sub(r'从(.{2,10})角度(?:来[看说])?', r'从\1来看', text)
        text = re.sub(r'就(.{2,10})而言', r'\1这块', text)
        return text

    @classmethod
    def restructure_prefix_clauses(cls, text):
        text = re.sub(r'^在(.{2,20})(?:情况下|条件下|时)', r'\1时', text)
        text = re.sub(r'^当(.{2,20})时', r'\1时', text)
        return text

    @classmethod
    def restructure_sentence_patterns(cls, text):
        text = re.sub(
            r'总结(.{3,20})，分析(.{3,20})，并展望(.{3,20})',
            r'对\1进行了总结，分析了\2，并对\3进行了展望', text)
        text = re.sub(
            r'总结(.{3,20})，分析(.{3,20})，展望(.{3,20})',
            r'对\1进行了总结，分析了\2，并对\3进行了展望', text)
        text = re.sub(r'是结论与展望，', '为结论和展望部分，本文', text)
        text = text.replace('现有研究的局限性', '现有研究存在的不足')
        text = text.replace('的研究成果，', '的研究工作，')
        return text

    @classmethod
    def check_sentence_length(cls, text):
        sentences = re.split(r'[。！？]', text)
        long_sents = [(i, s, len(s)) for i, s in enumerate(sentences) if len(s) > cls.MAX_SENTENCE_LENGTH]
        return long_sents

    @classmethod
    def check_de_density(cls, text):
        sentences = re.split(r'[。！？]', text)
        over = [(i, s[:80], s.count('的')) for i, s in enumerate(sentences) if s.count('的') > 2]
        return len(over) == 0, over

    @classmethod
    def reduce_de_density(cls, text):
        text = re.sub(r'(较高|较低|较好|较差|较强|较弱|较大|较小|较多|较少)的', r'\1', text)
        text = re.sub(r'(主要|基本|核心|关键|重要|根本|本质)的', r'\1', text)
        text = re.sub(r'(不同|相同|类似|相似)的', r'\1', text)
        return text

    @classmethod
    def reorder_clauses(cls, text):
        m = re.match(r'为(.{3,40})(?:，|,)\s*(从|通过|利用|用|采用)(.{5,80})', text)
        if m and '本文' not in text:
            purpose = m.group(1).strip()
            verb = m.group(2).strip()
            action_body = m.group(3).strip()
            text = f"本文通过{verb}{action_body}，来{purpose}"
        return text

    @classmethod
    def vary_sentence_lengths(cls, text):
        sentences = re.split(r'(?<=[。！？])', text)
        if len(sentences) < 3:
            return text
        lens = [len(s) for s in sentences if len(s.strip()) > 3]
        if len(lens) < 3:
            return text
        avg = sum(lens) / len(lens)
        variance = sum((l - avg) ** 2 for l in lens) / len(lens)
        std = variance ** 0.5
        if std < 10:
            result = []
            i = 0
            while i < len(sentences):
                s = sentences[i]
                if len(s) < 30 and i + 1 < len(sentences) and len(sentences[i+1]) < 40:
                    s = s.rstrip('。！？') + '，' + sentences[i+1]
                    i += 2
                else:
                    i += 1
                result.append(s)
            text = ''.join(result)
        return text


# ============================================================================
# 第四部分：格式规则
# ============================================================================

class FormatRules:
    """格式规范"""
    CITE_PATTERN = re.compile(r'(\[\d+(?:[-,]\d+)*\])')
    BODY_FONT_SIZE = 12
    BODY_FONT_NAME = '宋体'


# ============================================================================
# 第五部分：降AI写作引擎（v4.0：14步骤管线）
# ============================================================================

class DeAIWriter:
    """
    降AI写作引擎 —— 十四原则全套实现（v4.1折中版）
    
    十四步处理管线：
        Step 0: 英文术语中文化（扩展字典）
        Step 1: 砍虚词（原则①）—— 160+抽象动词替换
        Step 2: 去文言（原则②）—— 单字→双字 + 连接词 + 代词（扩展）
        Step 3: 句式重构（原则⑥）—— 单字拆双字、符号转文字
        Step 4: 切长句 + 展开括号（原则③）—— 扩展切开点
        Step 5: 加主语（原则④）
        Step 6: 数字毛边（原则⑤）
        Step 7: 砍套话（原则⑦）—— 35+学术AI套话模板
        Step 8: 拆排比（原则⑧）—— 12种序列结构
        Step 9: 转被动（原则⑨）—— 被字句转主动句（扩展）
        Step 10: 削程度（原则⑩）—— 35+过度强调词
        Step 11: 拆句框 + 变节奏（原则⑪）
        Step 12: 段落重排（原则⑫）
        Step 13: 去引述腔（原则⑬）—— 数据引述口语化【v4新增】
        Step 14: 同义词轮换（原则⑭）—— 段落内避免重复【v4新增】
    """

    def __init__(self, seed=None):
        self.rules = DeAIRules()
        self.sent_rules = SentenceRules()
        self.rng = random.Random(seed or 42)
        self._repl_counter = {}
        self._synonym_tracker = {}  # v4.0: 跟踪同义词使用

    def deai(self, text):
        if not text or len(text.strip()) < 10:
            return text

        result = text
        self._repl_counter = {}
        self._synonym_tracker = {}

        # Step 0: 英文术语中文化
        result = self._chineseify_english_terms(result)

        # Step 1: 砍虚词
        result = self._cut_abstract_verbs(result)

        # Step 2: 去文言
        result = self._replace_literary_words(result)

        # Step 3: 句式重构
        result = self._restructure_sentence(result)

        # Step 4: 切长句 + 展开括号
        result = self._optimize_sentence_length(result)

        # Step 5: 加主语
        result = self._add_subject(result)

        # Step 6: 数字毛边
        result = self._add_number_fuzz(result)

        # Step 7: 砍套话
        result = self._remove_academic_cliches(result)

        # Step 8: 拆排比
        result = self._break_parallel_structures(result)

        # Step 9: 转被动
        result = self._convert_passive_voice(result)

        # Step 10: 削程度
        result = self._reduce_overemphasis(result)

        # Step 11: 拆句框 + 变节奏
        result = self._break_final_frames(result)

        # Step 12: 段落重排
        result = self._restructure_paragraph(result)

        # Step 13: 去引述腔（v4新增）
        result = self._remove_data_reference_tone(result)

        # Step 14: 同义词轮换（v4新增）
        result = self._synonym_rotation(result)

        return result

    # ──────────────── Step 0: 英文术语中文化 ────────────────
    def _chineseify_english_terms(self, text):
        term_map = self.rules.ENGLISH_TERMS_CN
        sorted_terms = sorted(term_map.keys(), key=len, reverse=True)
        for eng in sorted_terms:
            chn = term_map[eng]
            if eng in text:
                text = text.replace(eng, chn)
            if f'({eng})' in text:
                text = text.replace(f'({eng})', f'({chn})')
            if f'（{eng}）' in text:
                text = text.replace(f'（{eng}）', f'（{chn}）')
        return text

    # ──────────────── Step 1: 砍虚词 ────────────────
    def _cut_abstract_verbs(self, text):
        sorted_words = sorted(
            self.rules.CUT_ABSTRACT_VERBS.items(),
            key=lambda x: len(x[0]), reverse=True
        )
        for word, replacements in sorted_words:
            if word not in text:
                continue
            if word in self.rules.NEVER_REPLACE:
                continue
            protect_ctx = self.rules.VERB_PROTECT_CONTEXTS.get(word, '')
            if protect_ctx:
                text = self._safe_replace_word(text, word, replacements, protect_ctx)
            else:
                text = self._rotate_replace(text, word, replacements)
        return text

    def _safe_replace_word(self, text, word, replacements, protect_pattern):
        repls = [r for r in replacements if r]
        if not repls:
            pattern = re.escape(word) + r'(?!' + protect_pattern + r')'
            return re.sub(pattern, '', text)
        pattern = re.escape(word) + r'(?!' + protect_pattern + r')'
        word_key = word
        if word_key not in self._repl_counter:
            self._repl_counter[word_key] = 0

        def replacer(m):
            idx = self._repl_counter[word_key] % len(repls)
            self._repl_counter[word_key] += 1
            return repls[idx]

        return re.sub(pattern, replacer, text)

    def _rotate_replace(self, text, word, replacements):
        repls = [r for r in replacements if r]
        if not repls:
            return text.replace(word, '')
        word_key = word
        if word_key not in self._repl_counter:
            self._repl_counter[word_key] = 0
        result = []
        last_end = 0
        for m in re.finditer(re.escape(word), text):
            result.append(text[last_end:m.start()])
            idx = self._repl_counter[word_key] % len(repls)
            result.append(repls[idx])
            self._repl_counter[word_key] += 1
            last_end = m.end()
        result.append(text[last_end:])
        return ''.join(result)

    # ──────────────── Step 2: 去文言 ────────────────
    def _replace_literary_words(self, text):
        text = re.sub(r'(?<!并|而)(?<!并且)(?<!而且)且(?!且)', '并且', text)
        for old, new in self.rules.SINGLE_TO_DOUBLE.items():
            if old == '且':
                continue
            if old in text:
                text = text.replace(old, new)
        for pattern, replacement in self.rules.SINGLE_TO_DOUBLE_SAFE:
            text = re.sub(pattern, replacement, text)
        for old, new in self.rules.CONNECTOR_REPLACE.items():
            if old in text:
                text = text.replace(old, new)
        text = re.sub(r'(?<!即|必|要|军)将(?!要|来|军|领|近)', '把', text)
        text = re.sub(r'(?<!使|即|促|假|致|迫|驱)使(?!用|得|命|然|节|者|徒|团|劲)', '让', text)
        for old, new in self.rules.CONCEPT_DEGRADE.items():
            if old in text:
                text = text.replace(old, new)
        return text

    # ──────────────── Step 3: 句式重构 ────────────────
    def _restructure_sentence(self, text):
        for pattern, replacement in self.rules.SHORT_TO_LONG_RULES:
            text = re.sub(pattern, replacement, text)
        for sym, word in self.rules.SYMBOL_TO_WORD.items():
            if sym in text:
                text = re.sub(r'(\d)' + re.escape(sym) + r'(\d)', r'\1' + word + r'\2', text)
                text = re.sub(r'(\w\d)' + re.escape(sym) + r'(\w\d)', r'\1' + word + r'\2', text)
        return text

    # ──────────────── Step 4: 切长句 + 展开括号 ────────────────
    def _optimize_sentence_length(self, text):
        text = self.sent_rules.reorder_clauses(text)
        text = self.sent_rules.expand_parentheses(text)
        text = self.sent_rules.split_long_sentence(text)
        return text

    # ──────────────── Step 5: 加主语 ────────────────
    def _add_subject(self, text):
        if any(sub in text for sub in self.rules.SUBJECT_POOL):
            return text
        if re.match(r'^\s*(在|根据|随着|通过|基于|为了|按照|从|由|拿|用|靠)', text):
            subj = self.rng.choice(self.rules.SUBJECT_POOL[:4])
            text = subj + text
        return text

    # ──────────────── Step 6: 数字毛边 ────────────────
    def _add_number_fuzz(self, text):
        fuzz_words = ["以上", "左右", "大约", "不到", "超过"]
        text = re.sub(r'(\d{2,3})\s*km(?=[。，、；\s]|$)',
                      lambda m: f'{m.group(1)}公里{self.rng.choice(fuzz_words[:3])}', text)
        text = re.sub(r'(\d{2,3})\s*m(?=[。，、；\s]|$)',
                      lambda m: f'{m.group(1)}米{self.rng.choice(fuzz_words[:3])}', text)
        text = re.sub(r'(\d{1,2})\s*次(?=[。，、；\s]|$)',
                      lambda m: f'{m.group(1)}次{self.rng.choice(fuzz_words[:3])}', text)
        # v4.0: 更多数据类数字毛边
        text = re.sub(r'(\d{2,3})\s*%(?=[。，、；\s]|$)',
                      lambda m: f'{m.group(1)}%{self.rng.choice(fuzz_words[:2])}', text)
        text = re.sub(r'(\d{2,4})\s*个(?=[。，、；\s]|$)',
                      lambda m: f'{m.group(1)}个{self.rng.choice(fuzz_words[:2])}', text)
        text = re.sub(r'(\d{1,3})\s*倍(?=[。，、；\s]|$)',
                      lambda m: f'{m.group(1)}倍{self.rng.choice(fuzz_words[:2])}', text)
        return text

    # ──────────────── Step 7: 砍套话 ────────────────
    def _remove_academic_cliches(self, text):
        for pattern, replacement, probability in self.rules.ACADEMIC_CLICHE_PATTERNS:
            if self.rng.random() < probability and re.search(pattern, text):
                text = re.sub(pattern, replacement, text)
        return text

    # ──────────────── Step 8: 拆排比 ────────────────
    def _break_parallel_structures(self, text):
        for pattern, replacement in self.rules.PARALLEL_PATTERNS:
            if re.search(pattern, text):
                text = re.sub(pattern, replacement, text)
        return text

    # ──────────────── Step 9: 转被动 ────────────────
    def _convert_passive_voice(self, text):
        for pattern, replacement in self.rules.PASSIVE_PATTERNS:
            if re.search(pattern, text):
                text = re.sub(pattern, replacement, text)
        return text

    # ──────────────── Step 10: 削程度 ────────────────
    def _reduce_overemphasis(self, text):
        for word, replacements in self.rules.OVEREMPHASIS_WORDS.items():
            if word not in text:
                continue
            repls = [r for r in replacements if r]
            if not repls:
                text = text.replace(word, '')
                continue
            text = text.replace(word, self.rng.choice(repls))
        return text

    # ──────────────── Step 11: 拆句框 + 变节奏 ────────────────
    def _break_final_frames(self, text):
        text = self.sent_rules.break_shide_structure(text)
        text = self.sent_rules.break_zaizhong_frame(text)
        text = self.sent_rules.restructure_prefix_clauses(text)
        ok, over = self.sent_rules.check_de_density(text)
        if not ok:
            text = self.sent_rules.reduce_de_density(text)
        text = self.sent_rules.restructure_sentence_patterns(text)
        text = self.sent_rules.vary_sentence_lengths(text)
        return text

    # ──────────────── Step 12: 段落重排 ────────────────
    def _restructure_paragraph(self, text):
        if re.match(r'^(?:目前|近年来|当前|现如今|当下|现阶段)', text) and '本文' in text:
            sentences = re.split(r'(?<=[。！？])', text)
            if len(sentences) >= 3:
                for i, s in enumerate(sentences):
                    if '本文' in s and i > 1:
                        s_moved = sentences.pop(i)
                        sentences.insert(1, s_moved)
                        break
                text = ''.join(sentences)
        return text

    # ──────────────── Step 13: 去引述腔（v4新增） ────────────────
    def _remove_data_reference_tone(self, text):
        for pattern, replacement in self.rules.DATA_REFERENCE_PATTERNS:
            if re.search(pattern, text):
                text = re.sub(pattern, replacement, text)
        return text

    # ──────────────── Step 14: 同义词轮换（v4新增） ────────────────
    def _synonym_rotation(self, text):
        for group in self.rules.SYNONYM_GROUPS:
            word = group[0]
            if word not in text:
                continue
            count = text.count(word)
            if count < 2:
                continue
            alt_words = group[1:]
            positions = []
            start = 0
            while True:
                idx = text.find(word, start)
                if idx == -1:
                    break
                positions.append(idx)
                start = idx + 1
            if len(positions) < 2:
                continue
            chars = list(text)
            for i in range(1, len(positions)):
                alt = self.rng.choice(alt_words)
                pos = positions[i]
                if chars[pos:pos+len(word)] == list(word):
                    chars[pos:pos+len(word)] = list(alt)
            text = ''.join(chars)
        return text

    # ──────────────── AI风险评估 ────────────────
    def check_ai_risk(self, text):
        issues = []
        abstract_found = [w for w in self.rules.CUT_ABSTRACT_VERBS if w in text]
        if abstract_found:
            issues.append(f"虚词残留: {', '.join(abstract_found[:6])}")
        literary_found = [w for w in self.rules.SINGLE_TO_DOUBLE if w in text]
        if literary_found:
            issues.append(f"文言残留: {', '.join(literary_found[:5])}")
        long_sents = self.sent_rules.check_sentence_length(text)
        if long_sents:
            issues.append(f"超长句: {len(long_sents)}句>{self.sent_rules.MAX_SENTENCE_LENGTH}字")
        sentences = [s for s in re.split(r'[。！？]', text) if len(s.strip()) > 2]
        if sentences:
            avg_len = sum(len(s) for s in sentences) / len(sentences)
            if avg_len > 45:
                issues.append(f"平均句长{avg_len:.0f}字，建议<45字")
            lens = [len(s) for s in sentences]
            if len(lens) >= 3:
                var = sum((l - avg_len)**2 for l in lens) / len(lens)
                if var**0.5 < 8:
                    issues.append(f"句长过于均匀(σ={var**0.5:.1f})，AI特征明显")
        connector_found = [w for w in self.rules.CONNECTOR_REPLACE if w in text]
        if connector_found:
            issues.append(f"连接词残留: {', '.join(connector_found[:4])}")
        ok, over = self.sent_rules.check_de_density(text)
        if not ok:
            issues.append(f"「的」超标: {len(over)}句>2个「的」")
        cliche_found = []
        for pattern, _, _ in self.rules.ACADEMIC_CLICHE_PATTERNS:
            if re.search(pattern, text):
                key = pattern.split(r'(?:')[0].split('的?')[0][:20]
                cliche_found.append(key.strip(r'^('))
        if cliche_found:
            issues.append(f"套话残留({len(cliche_found)}处)")
        parallel_found = sum(1 for p, _ in self.rules.PARALLEL_PATTERNS if re.search(p, text))
        if parallel_found:
            issues.append(f"排比结构: {parallel_found}处")
        passive_count = sum(len(re.findall(p, text)) for p, _ in self.rules.PASSIVE_PATTERNS)
        if passive_count >= 2:
            issues.append(f"被动残留: {passive_count}处")
        emphasis_found = [w for w in self.rules.OVEREMPHASIS_WORDS if w in text]
        if emphasis_found:
            issues.append(f"强调词残留: {', '.join(emphasis_found[:4])}")
        # v4.0 新增：引述腔检测
        data_ref_found = sum(1 for p, _ in self.rules.DATA_REFERENCE_PATTERNS if re.search(p, text))
        if data_ref_found:
            issues.append(f"引述腔残留: {data_ref_found}处")
        score = self._calculate_ai_score(text, issues)
        if score < 15:
            return "低风险", issues, score
        elif score < 30:
            return "中风险", issues, score
        else:
            return "高风险", issues, score

    def _calculate_ai_score(self, text, issues):
        score = 0
        char_count = max(len(text), 1)
        abstract_count = sum(1 for w in self.rules.CUT_ABSTRACT_VERBS
                           if w in text and w not in self.rules.NEVER_REPLACE)
        score += (abstract_count / char_count) * 100 * 10
        literary_count = sum(1 for w in self.rules.SINGLE_TO_DOUBLE if w in text)
        score += (literary_count / char_count) * 100 * 10
        conn_count = sum(1 for w in self.rules.CONNECTOR_REPLACE if w in text)
        score += (conn_count / char_count) * 100 * 15
        cliche_count = sum(1 for p, _, _ in self.rules.ACADEMIC_CLICHE_PATTERNS if re.search(p, text))
        score += (cliche_count / char_count) * 100 * 15
        parallel_count = sum(1 for p, _ in self.rules.PARALLEL_PATTERNS if re.search(p, text))
        score += parallel_count * 20
        passive_count = sum(len(re.findall(p, text)) for p, _ in self.rules.PASSIVE_PATTERNS)
        score += passive_count * 10
        emphasis_count = sum(1 for w in self.rules.OVEREMPHASIS_WORDS if w in text)
        score += emphasis_count * 10
        # v4.0: 引述腔惩罚（权重较轻，主要是检测指标）
        data_ref_count = sum(1 for p, _ in self.rules.DATA_REFERENCE_PATTERNS if re.search(p, text))
        score += data_ref_count * 3
        sentences = [s for s in re.split(r'[。！？]', text) if len(s.strip()) > 2]
        if sentences:
            lens = [len(s) for s in sentences]
            avg_len = sum(lens) / len(lens)
            if avg_len > 60:
                score += 15
            elif avg_len > 55:
                score += 10
            elif avg_len > 50:
                score += 5
            over65 = sum(1 for l in lens if l > 65)
            score += over65 * 5
            if len(lens) >= 3:
                var = sum((l - avg_len)**2 for l in lens) / len(lens)
                if var**0.5 < 8:
                    score += 15
                elif var**0.5 < 12:
                    score += 8
            over_de = sum(1 for s in sentences if s.count('的') > 2)
            score += over_de * 3
        return min(round(score), 100)


# ============================================================================
# 第六部分：核心处理流水线（v4.0）
# ============================================================================

class PaperDeAIAgent:
    """论文降AI智能体 v4.1 折中增强版 —— 完整的处理流水线"""

    def __init__(self, original_path, rewritten_path, output_path, seed=None):
        self.original_path = original_path
        self.rewritten_path = rewritten_path
        self.output_path = output_path
        self.charter = PaperCharter()
        self.format_rules = FormatRules()
        self.deai_rules = DeAIRules()
        self.deai_writer = DeAIWriter(seed=seed)
        self.orig_doc = None
        self.rewritten_doc = None
        self.stats = {
            "protected_paragraphs": 0,
            "modified_paragraphs": 0,
            "deai_processed": 0,
            "deai_checks": [],
            "ai_scores": [],
            "citations_fixed": 0,
            "images_preserved": 0,
            "errors": [],
            "overall_ai_score": 0,
        }

    def run(self):
        print("=" * 65)
        print("  论文降AI智能体 v4.0 启动")
        print("  基于十四原则：词典翻倍，目标降AI率95%+")
        print("=" * 65)
        self._load_documents()
        self._replace_body_text()
        self._deai_reprocess()
        self._deai_quality_check()
        self._fix_citations()
        self._verify()
        self._save()
        self._report()
        return self.stats

    def _load_documents(self):
        print("\n[1/7] 加载文档...")
        self.orig_doc = docx.Document(self.original_path)
        self.rewritten_doc = docx.Document(self.rewritten_path)
        orig_len = len(self.orig_doc.paragraphs)
        rewritten_len = len(self.rewritten_doc.paragraphs)
        print(f"  原始模板: {orig_len} 段")
        print(f"  降AI版本: {rewritten_len} 段")
        print(f"  保护区:   0-{self.charter.PROTECTED_END - 1}")
        print(f"  修改区:   {self.charter.BODY_START}+")
        self.stats["protected_paragraphs"] = self.charter.PROTECTED_END

    def _replace_body_text(self):
        print("\n[2/7] 替换正文内容...")
        orig_paras = self.orig_doc.paragraphs
        rewritten_paras = self.rewritten_doc.paragraphs
        end = min(len(orig_paras), len(rewritten_paras))
        modified = 0
        for idx in range(self.charter.BODY_START, end):
            p_orig = orig_paras[idx]
            p_rewritten = rewritten_paras[idx]
            if not p_rewritten.text.strip():
                continue
            if p_orig.runs:
                p_orig.runs[0].text = p_rewritten.text
                for r in p_orig.runs[1:]:
                    r.text = ''
            else:
                p_orig.add_run(p_rewritten.text)
            modified += 1
        self.stats["modified_paragraphs"] = modified
        print(f"  已替换: {modified} 段正文")

    def _deai_reprocess(self):
        print("\n[3/7] 对正文执行14步降AI处理（v4.0）...")
        processed = 0
        for idx in range(self.charter.BODY_START, len(self.orig_doc.paragraphs)):
            para = self.orig_doc.paragraphs[idx]
            text = para.text.strip()
            if len(text) < 20:
                continue
            new_text = self.deai_writer.deai(text)
            _, _, ai_score = self.deai_writer.check_ai_risk(new_text)
            if new_text != text:
                if para.runs:
                    para.runs[0].text = new_text
                    for r in para.runs[1:]:
                        r.text = ''
                else:
                    para.add_run(new_text)
            self.stats["ai_scores"].append((idx, ai_score))
            processed += 1
        self.stats["deai_processed"] = processed
        if self.stats["ai_scores"]:
            avg = sum(s for _, s in self.stats["ai_scores"]) / len(self.stats["ai_scores"])
            self.stats["overall_ai_score"] = round(avg, 1)
            print(f"  已处理: {processed} 段 | 平均AI分: {avg:.1f}/100"
                  f" ({'优秀' if avg < 15 else '良好' if avg < 30 else '待改进'})")

    def _deai_quality_check(self):
        print("\n[4/7] 降AI质量检查（十四原则逐段扫描）...")
        issues_found = []
        for idx in range(self.charter.BODY_START, len(self.orig_doc.paragraphs)):
            text = self.orig_doc.paragraphs[idx].text.strip()
            if len(text) < 20:
                continue
            risk, detail, score = self.deai_writer.check_ai_risk(text)
            if risk in ("中风险", "高风险"):
                issues_found.append((idx, risk, detail, score))
        if issues_found:
            print(f"  !! 发现 {len(issues_found)} 段有AI风险:")
            for idx, risk, detail, score in issues_found[:15]:
                print(f"    段{idx} [{risk}|{score}分]: {'; '.join(detail[:3])}")
        else:
            print("  OK 所有段落通过十四原则检查！")
        self.stats["deai_checks"] = issues_found

    def _fix_citations(self):
        print("\n[5/7] 修复引用上标...")
        cite_pat = self.format_rules.CITE_PATTERN
        total_fixed = 0
        for para in self.orig_doc.paragraphs:
            total_fixed += self._fix_para_citations(para, cite_pat)
        for table in self.orig_doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        total_fixed += self._fix_para_citations(para, cite_pat)
        self.stats["citations_fixed"] = total_fixed
        print(f"  引用上标: {total_fixed} 处")

    def _fix_para_citations(self, para, cite_pat):
        text = para.text
        if '[' not in text or not cite_pat.search(text):
            return 0
        for run in para.runs:
            run.text = ''
        parts = cite_pat.split(text)
        fixed = 0
        for i, part in enumerate(parts):
            if not part:
                continue
            if cite_pat.fullmatch(part):
                run = para.add_run(part)
                run.font.superscript = True
                fixed += 1
            else:
                if i == 0 and para.runs:
                    para.runs[0].text = part
                else:
                    para.add_run(part)
        return fixed

    def _verify(self):
        print("\n[6/7] 验证...")
        orig2 = docx.Document(self.original_path)
        for idx in range(self.charter.PROTECTED_END):
            if idx >= len(self.orig_doc.paragraphs):
                break
            if orig2.paragraphs[idx].text != self.orig_doc.paragraphs[idx].text:
                self.stats["errors"].append(f"保护区段落{idx}被修改!")
        if not any("保护区" in e for e in self.stats["errors"]):
            print(f"  保护区 0-{self.charter.PROTECTED_END - 1}: OK 完整")
        else:
            for e in self.stats["errors"]:
                print(f"  ERR {e}")
        def count_images(doc):
            count = 0
            for p in doc.paragraphs:
                for r in p.runs:
                    count += len(r._element.findall(qn('w:drawing')))
                    count += len(r._element.findall(qn('w:pict')))
            return count
        orig_imgs = count_images(orig2)
        curr_imgs = count_images(self.orig_doc)
        self.stats["images_preserved"] = curr_imgs
        if orig_imgs == curr_imgs:
            print(f"  图片/签名: {orig_imgs}/{orig_imgs} OK 完整保留")
        else:
            self.stats["errors"].append(f"图片数量不一致: 原始{orig_imgs} vs 当前{curr_imgs}")

    def _save(self):
        print("\n[7/7] 保存...")
        try:
            self.orig_doc.save(self.output_path)
            print(f"  OK 已保存: {self.output_path}")
        except PermissionError:
            alt_path = str(Path(self.output_path).with_name(
                Path(self.output_path).stem + "_新")) + ".docx"
            self.orig_doc.save(alt_path)
            self.output_path = alt_path
            print(f"  文件被占用，已保存到: {alt_path}")

    def _report(self):
        print("\n" + "=" * 65)
        print("  处理报告 (v4.0)")
        print("=" * 65)
        print(f"  保护区段落:   {self.stats['protected_paragraphs']} 段")
        print(f"  修改段落:     {self.stats['modified_paragraphs']} 段")
        print(f"  降AI处理:     {self.stats['deai_processed']} 段")
        print(f"  总体AI分:     {self.stats['overall_ai_score']}/100")
        print(f"  AI风险段:     {len(self.stats['deai_checks'])} 段")


if __name__ == '__main__':
    print("论文降AI智能体 v4.0 已加载")
    print("十四原则：砍虚词 → 去文言 → 句式重构 → 切长句 → 加主语 → 数字毛边")
    print("         → 砍套话 → 拆排比 → 转被动 → 削程度 → 变节奏 → 段落重排")
    print("         → 去引述腔 → 同义词轮换")