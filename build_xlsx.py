"""Generate VCP atomic capability taxonomy + capability card Excel."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT = "/Users/bytedance/vibecoding/vcp-prd/vcp_capability_taxonomy.xlsx"

# (L1_code, L1_name_cn, L2_code, L2_name_cn, L3_code, L3_name_cn, L3_name_en, benchmark, eval_methods, default_priority, scope_note)
ROWS = [
    # A Visual Recognition
    ("A","Visual Recognition 视觉识别","A1","Coarse Recognition 粗粒度","A1.01","场景识别","Scene Recognition","MMBench CP / MMStar CP","auto","P1","回答 What is it? 中的整体场景"),
    ("A","Visual Recognition 视觉识别","A1","Coarse Recognition 粗粒度","A1.02","风格识别","Style Recognition","MMBench CP","auto","P2",""),
    ("A","Visual Recognition 视觉识别","A1","Coarse Recognition 粗粒度","A1.03","情绪识别","Emotion Recognition","MMBench CP","auto + human","P2",""),
    ("A","Visual Recognition 视觉识别","A1","Coarse Recognition 粗粒度","A1.04","主题识别","Topic Recognition","MMBench CP","auto","P2",""),
    ("A","Visual Recognition 视觉识别","A1","Coarse Recognition 粗粒度","A1.05","画质/美学","Image Quality / Aesthetics","MMBench CP","auto + human","P2",""),
    ("A","Visual Recognition 视觉识别","A2","Object Recognition 物体","A2.01","物体存在性","Object Existence","MME","auto","P0",""),
    ("A","Visual Recognition 视觉识别","A2","Object Recognition 物体","A2.02","物体类别","Object Category","ImageNet-style","auto","P0",""),
    ("A","Visual Recognition 视觉识别","A2","Object Recognition 物体","A2.03","开放词表识别","Open-Vocabulary Recognition","LVIS","auto","P0",""),
    ("A","Visual Recognition 视觉识别","A2","Object Recognition 物体","A2.04","物体属性识别","Attribute Recognition (color/shape/material/size/texture)","SEED / MME","auto","P0",""),
    ("A","Visual Recognition 视觉识别","A3","Fine-grained Entity 细粒度实体","A3.01","名人/地标/Logo/艺术品","Celebrity / Landmark / Logo / Artwork","MME","auto","P1",""),
    ("A","Visual Recognition 视觉识别","A3","Fine-grained Entity 细粒度实体","A3.02","商品/动植物/食物","Product / Animal & Plant / Food","iNaturalist","auto","P1",""),
    ("A","Visual Recognition 视觉识别","A3","Fine-grained Entity 细粒度实体","A3.03","车辆品牌型号","Vehicle Make & Model","Stanford Cars","auto","P2",""),
    ("A","Visual Recognition 视觉识别","A4","Text Recognition (OCR)","A4.01","印刷体识别","Printed Text OCR","OCRBench","auto","P0",""),
    ("A","Visual Recognition 视觉识别","A4","Text Recognition (OCR)","A4.02","手写识别","Handwritten OCR","OCRBench","auto","P1",""),
    ("A","Visual Recognition 视觉识别","A4","Text Recognition (OCR)","A4.03","场景文字","Scene Text OCR","TextVQA","auto","P0",""),
    ("A","Visual Recognition 视觉识别","A4","Text Recognition (OCR)","A4.04","多语种识别","Multilingual OCR","MLT","auto","P1",""),
    ("A","Visual Recognition 视觉识别","A4","Text Recognition (OCR)","A4.05","数学公式识别","Math Formula OCR","IM2LATEX","auto","P1",""),
    ("A","Visual Recognition 视觉识别","A4","Text Recognition (OCR)","A4.06","表格文字识别","Table Cell Text OCR","TableBench","auto","P1",""),
    ("A","Visual Recognition 视觉识别","A5","Face & Human","A5.01","人脸检测/属性","Face Detection / Facial Attribute","CelebA","auto","P2",""),
    ("A","Visual Recognition 视觉识别","A5","Face & Human","A5.02","视线/姿态","Gaze / Pose","-","auto + human","P2",""),
    # B Grounding
    ("B","Visual Grounding 视觉定位","B1","Referring Expression Comprehension (REC)","B1.01","短语定位 → bbox","Phrase Grounding → bbox","RefCOCO/+/g","auto","P0","Where is it?"),
    ("B","Visual Grounding 视觉定位","B1","Referring Expression Comprehension (REC)","B1.02","表达分割 → mask","Referring Expression Segmentation","gRefCOCO","auto","P1",""),
    ("B","Visual Grounding 视觉定位","B2","Referring Expression Generation (REG)","B2.01","区域 → 描述","Region → Caption","Visual Genome","auto + human","P1",""),
    ("B","Visual Grounding 视觉定位","B2","Referring Expression Generation (REG)","B2.02","密集描述","Dense Captioning","GRIT","human","P1",""),
    ("B","Visual Grounding 视觉定位","B3","Object Localization","B3.01","单物体检测","Single-object Detection","MMBench","auto","P0",""),
    ("B","Visual Grounding 视觉定位","B3","Object Localization","B3.02","多物体枚举(含框)","Multi-object Enumeration with boxes","Ferret-Bench","auto","P1",""),
    ("B","Visual Grounding 视觉定位","B4","Pointing / Keypoint","B4.01","点预测","Point Prediction","Molmo PixMo","auto","P0","Agent/Robotics 重要"),
    ("B","Visual Grounding 视觉定位","B4","Pointing / Keypoint","B4.02","关键点/轨迹","Keypoint / Trace","PIO Bench","auto","P1",""),
    ("B","Visual Grounding 视觉定位","B5","Visual Correspondence","B5.01","语义/功能/点匹配","Semantic / Functional / Point Matching","BLINK","auto","P2",""),
    ("B","Visual Grounding 视觉定位","B5","Visual Correspondence","B5.02","拼图/多视角","Jigsaw / Multi-view","BLINK","auto","P2",""),
    # C Spatial
    ("C","Spatial & Geometric 空间与几何","C1","2D Spatial Relation","C1.01","上下左右关系","Left/Right/Above/Below","MMBench FP-C","auto","P0",""),
    ("C","Spatial & Geometric 空间与几何","C1","2D Spatial Relation","C1.02","内含/邻近关系","Inside/Contains · Near/Far","SEED","auto","P1",""),
    ("C","Spatial & Geometric 空间与几何","C2","3D Spatial","C2.01","深度/相对深度","Depth / Relative Depth","BLINK","auto","P1",""),
    ("C","Spatial & Geometric 空间与几何","C2","3D Spatial","C2.02","遮挡/多视角/相机姿态","Occlusion / Multi-view / Camera Pose","BLINK","auto","P2",""),
    ("C","Spatial & Geometric 空间与几何","C3","Geometric","C3.01","形状/尺寸/对称/角度","Shape / Size / Symmetry / Angle","MathVista","auto","P1",""),
    ("C","Spatial & Geometric 空间与几何","C4","Reflectance & Material","C4.01","反射率/材质识别","Relative Reflectance / Material ID","BLINK","auto","P2",""),
    # D Counting
    ("D","Counting & Measurement 计数与量化","D1","Counting","D1.01","物体计数","Object Counting","TallyQA","auto","P0",""),
    ("D","Counting & Measurement 计数与量化","D1","Counting","D1.02","人群计数","Crowd Counting","-","auto","P2",""),
    ("D","Counting & Measurement 计数与量化","D1","Counting","D1.03","属性条件计数","Attribute-conditioned Counting","自建","auto","P0","如『红色苹果有几个』"),
    ("D","Counting & Measurement 计数与量化","D2","Comparison","D2.01","尺寸/数量/属性比较","Size / Quantity / Attribute Comparison","MMBench","auto","P1",""),
    ("D","Counting & Measurement 计数与量化","D3","Measurement","D3.01","长度/面积/距离估计","Length / Area / Distance Estimation","自建","auto + human","P2",""),
    # E Relation
    ("E","Relation & Interaction 关系与交互","E1","Object-Object Relation","E1.01","物-物物理/空间/比较关系","Physical / Spatial / Comparative Relation","VSR","auto","P1",""),
    ("E","Relation & Interaction 关系与交互","E2","Human-Object Interaction (HOI)","E2.01","动作/活动/工具使用","Action / Activity / Tool Use","HICO-DET","auto","P1",""),
    ("E","Relation & Interaction 关系与交互","E3","Person-Person Relation","E3.01","社会关系识别","Social Relation","PIPA","auto + human","P2",""),
    ("E","Relation & Interaction 关系与交互","E4","Nature Relation","E4.01","生态/生物关系","Ecological / Biological Relation","-","human","P2",""),
    # F Document
    ("F","Document & Structured 文档与结构化视觉","F1","Document Understanding","F1.01","版面分析与表单解析","Layout / Form / Receipt / Invoice Parsing","DocVQA","auto","P0",""),
    ("F","Document & Structured 文档与结构化视觉","F2","Chart Understanding","F2.01","图表问答","Chart QA (Bar/Line/Pie/Scatter)","ChartQA","auto","P0",""),
    ("F","Document & Structured 文档与结构化视觉","F2","Chart Understanding","F2.02","图表转表格","Chart-to-Table","PlotQA","auto","P1",""),
    ("F","Document & Structured 文档与结构化视觉","F3","Table Understanding","F3.01","表格结构识别/单元格QA","Table Structure / Cell-level QA","TableBench","auto","P1",""),
    ("F","Document & Structured 文档与结构化视觉","F4","Diagram / Flowchart","F4.01","流程图/技术图/思维导图","Flow Chart / Diagram / Mind Map","AI2D","auto","P1",""),
    ("F","Document & Structured 文档与结构化视觉","F5","GUI / Screenshot","F5.01","UI 元素识别","UI Element Detection / Icon","ScreenSpot","auto","P0","Agent 项目核心"),
    ("F","Document & Structured 文档与结构化视觉","F5","GUI / Screenshot","F5.02","GUI Grounding","GUI Grounding (for agents)","ScreenSpot-V2","auto","P0",""),
    ("F","Document & Structured 文档与结构化视觉","F6","Infographic","F6.01","信息图综合阅读","Infographic Reading","InfographicVQA","auto","P1",""),
    # G Knowledge
    ("G","Knowledge-intensive 知识密集型","G1","Commonsense","G1.01","日常/物理常识","Daily / Physical Commonsense","MMBench LR","auto","P1",""),
    ("G","Knowledge-intensive 知识密集型","G2","World & Cultural","G2.01","地理/历史/Meme/流行文化","Geography / History / Meme / Pop Culture","MMMU","auto + human","P1",""),
    ("G","Knowledge-intensive 知识密集型","G3","Domain Knowledge","G3.01","医疗影像","Medical Imaging","PMC-VQA","human","P2","专家人评必需"),
    ("G","Knowledge-intensive 知识密集型","G3","Domain Knowledge","G3.02","科学图表/工程/法律","Scientific / Engineering / Legal","MMMU","human","P2",""),
    # H Reasoning
    ("H","Reasoning 推理","H1","Logical Reasoning","H1.01","演绎/归纳/IQ","Deductive / Inductive / IQ (Raven)","MMStar LR / BLINK","auto","P1",""),
    ("H","Reasoning 推理","H2","Mathematical Reasoning","H2.01","几何/算术/统计阅读","Geometry / Arithmetic-from-image / Stats","MathVista","auto","P0",""),
    ("H","Reasoning 推理","H3","Causal / Temporal","H3.01","因果/未来预测/过程","Future Prediction / Cause-Effect / Procedure","SEED temporal","auto + human","P1",""),
    ("H","Reasoning 推理","H4","Functional Reasoning","H4.01","可供性/身份/功能推理","Affordance / Identity / Function","MMBench","auto","P1",""),
    ("H","Reasoning 推理","H5","Code / Structured","H5.01","图转代码/图转图表代码","Code from Image / Chart-to-Code","Design2Code","auto + human","P1",""),
    # I Generative
    ("I","Generative Description 生成式描述","I1","Captioning","I1.01","短/长/风格化描述","Short / Detailed / Stylized Caption","COCO / DCI","llm-judge + human","P0",""),
    ("I","Generative Description 生成式描述","I2","Storytelling","I2.01","多图叙事","Multi-image Narrative","VIST","human","P2",""),
    ("I","Generative Description 生成式描述","I3","Difference Description","I3.01","差异/变化描述","Spot-the-Diff / Change Captioning","Spot-the-Diff","auto + human","P1",""),
    # J Trust
    ("J","Trustworthiness 可信与鲁棒","J1","Hallucination Resistance","J1.01","物体/属性/关系幻觉","Object / Attribute / Relation Hallucination","POPE / HallusionBench","auto","P0",""),
    ("J","Trustworthiness 可信与鲁棒","J2","Forensics / Authenticity","J2.01","Deepfake / 篡改 / AIGC 检测","Deepfake / Manipulation / AIGC Detection","BLINK Forensic","auto","P1",""),
    ("J","Trustworthiness 可信与鲁棒","J3","Safety","J3.01","NSFW/暴力/PII","NSFW / Violence / PII","自建","auto + human","P0",""),
    ("J","Trustworthiness 可信与鲁棒","J4","Bias / Fairness","J4.01","人口统计学偏见","Demographic Bias","FairFace","auto + human","P1",""),
]

CARD_HEADERS = [
    ("capability_id",          "string",   "如 B1.01.phrase_grounding；全平台唯一"),
    ("L1_code",                "enum A-J", "L1 域代号"),
    ("L1_name",                "string",   "L1 域名（中英）"),
    ("L2_code",                "string",   "L2 子能力代号"),
    ("L2_name",                "string",   "L2 子能力名"),
    ("L3_code",                "string",   "L3 原子任务代号"),
    ("L3_name_cn",             "string",   "L3 原子任务中文名"),
    ("L3_name_en",             "string",   "L3 原子任务英文名"),
    ("definition",             "text",     "能力业务定义（一句话）"),
    ("priority",               "enum",     "P0 / P1 / P2，业务价值优先级"),
    ("business_scenes",        "list",     "对应业务场景，如 agent.screen_grounding"),
    ("owner",                  "string",   "策略产品 owner"),
    ("primary_benchmark",      "string",   "主对外评测集"),
    ("internal_fresh_set",     "string",   "自建未泄漏 eval 集 ID"),
    ("eval_methods",           "enum",     "auto / human / crowdtest / llm-judge / 组合"),
    ("eval_weight_auto",       "float",    "自动评测权重 0-1"),
    ("eval_weight_human",      "float",    "专家人评权重 0-1"),
    ("eval_weight_crowdtest",  "float",    "众测权重 0-1"),
    ("metrics",                "list",     "如 Acc@0.5 / mIoU / BLEU"),
    ("current_score",          "float",    "当前能力分（聚合后）"),
    ("sota_score",             "float",    "同尺寸竞品 / SOTA 分"),
    ("target_next_iter",       "float",    "下一轮目标分"),
    ("gap_to_sota",            "float",    "= sota_score - current_score（自动计算）"),
    ("sft_count",              "int",      "已投入 SFT 数据条数"),
    ("source_human_pct",       "%",        "数据来源 - 人工 占比"),
    ("source_distill_pct",     "%",        "数据来源 - 强模型蒸馏 占比"),
    ("source_synth_pct",       "%",        "数据来源 - 程序化合成 占比"),
    ("quality_pass_rate",      "%",        "数据质量抽检通过率"),
    ("data_gap_estimate",      "text",     "数据缺口估计"),
    ("upstream_deps",          "list",     "上游依赖能力（影响本能力）"),
    ("downstream_users",       "list",     "下游消费者（被本能力影响）"),
    ("eval_set_valid_until",   "date",     "评测集有效期，到期换题"),
    ("last_updated",           "date",     "卡片最后更新时间"),
    ("status",                 "enum",     "draft / active / deprecated"),
    ("notes",                  "text",     "备注"),
]

PRIORITY_VALUES = ["P0", "P1", "P2"]
EVAL_METHOD_VALUES = ["auto", "human", "crowdtest", "llm-judge", "auto + human", "auto + crowdtest", "auto + llm-judge", "human + crowdtest"]
STATUS_VALUES = ["draft", "active", "deprecated"]

# styles
HEADER_FILL = PatternFill("solid", fgColor="1F2937")
HEADER_FONT = Font(name="Helvetica", size=11, bold=True, color="FFFFFF")
SUB_FILL = PatternFill("solid", fgColor="374151")
SUB_FONT = Font(name="Helvetica", size=10, bold=True, color="E5E7EB")
P0_FILL = PatternFill("solid", fgColor="FEE2E2")
P1_FILL = PatternFill("solid", fgColor="FEF3C7")
P2_FILL = PatternFill("solid", fgColor="DCFCE7")
THIN = Side(style="thin", color="D1D5DB")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


def style_header_row(ws, row_idx, n_cols, fill=HEADER_FILL, font=HEADER_FONT):
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.fill = fill
        cell.font = font
        cell.alignment = CENTER
        cell.border = BORDER


def main():
    wb = Workbook()

    # === Sheet 1: 能力总表（taxonomy + capability card） ===
    ws = wb.active
    ws.title = "能力总表"

    headers = [h[0] for h in CARD_HEADERS]
    ws.append(headers)
    style_header_row(ws, 1, len(headers))
    ws.row_dimensions[1].height = 32

    for r in ROWS:
        l1c, l1n, l2c, l2n, l3c, l3cn, l3en, bench, evalm, prio, note = r
        cap_id = f"{l3c}.{l3en.split(' ')[0].lower().replace('/', '_')}"
        weights = {"auto": (1.0, 0, 0), "human": (0, 1.0, 0), "crowdtest": (0, 0, 1.0),
                   "llm-judge": (1.0, 0, 0),
                   "auto + human": (0.6, 0.4, 0), "auto + crowdtest": (0.7, 0, 0.3),
                   "auto + llm-judge": (1.0, 0, 0), "human + crowdtest": (0, 0.6, 0.4),
                   "llm-judge + human": (0.6, 0.4, 0)}
        wa, wh, wc = weights.get(evalm, (1.0, 0, 0))
        row = [
            cap_id, l1c, l1n, l2c, l2n, l3c, l3cn, l3en,
            "",                    # definition (留给 owner 填)
            prio,
            "",                    # business_scenes
            "",                    # owner
            bench,                 # primary_benchmark
            f"{l3c}_internal_v1",  # internal_fresh_set
            evalm,
            wa, wh, wc,
            "",                    # metrics
            "", "", "",            # current / sota / target
            "",                    # gap (formula below)
            "", "", "", "",        # sft_count, source_*_pct
            "",                    # quality_pass_rate
            "",                    # data_gap_estimate
            "", "",                # upstream / downstream
            "", "",                # eval_set_valid_until / last_updated
            "draft",
            note,
        ]
        ws.append(row)

    n_data_rows = len(ROWS)
    last_row = n_data_rows + 1

    # gap_to_sota 公式
    gap_col = headers.index("gap_to_sota") + 1
    cur_col = headers.index("current_score") + 1
    sota_col = headers.index("sota_score") + 1
    for r_idx in range(2, last_row + 1):
        ws.cell(row=r_idx, column=gap_col,
                value=f"=IFERROR({get_column_letter(sota_col)}{r_idx}-{get_column_letter(cur_col)}{r_idx},\"\")")

    # 优先级颜色
    prio_col = headers.index("priority") + 1
    for r_idx in range(2, last_row + 1):
        cell = ws.cell(row=r_idx, column=prio_col)
        if cell.value == "P0":
            cell.fill = P0_FILL
        elif cell.value == "P1":
            cell.fill = P1_FILL
        elif cell.value == "P2":
            cell.fill = P2_FILL
        cell.alignment = CENTER

    # 边框 + 行高
    for r_idx in range(2, last_row + 1):
        for c in range(1, len(headers) + 1):
            ws.cell(row=r_idx, column=c).border = BORDER
            if c not in (prio_col,):
                ws.cell(row=r_idx, column=c).alignment = LEFT

    # 列宽
    widths = {
        "capability_id": 28, "L1_code": 8, "L1_name": 28, "L2_code": 8, "L2_name": 32,
        "L3_code": 9, "L3_name_cn": 22, "L3_name_en": 32, "definition": 36,
        "priority": 9, "business_scenes": 22, "owner": 12,
        "primary_benchmark": 22, "internal_fresh_set": 22, "eval_methods": 18,
        "eval_weight_auto": 10, "eval_weight_human": 10, "eval_weight_crowdtest": 10,
        "metrics": 18, "current_score": 12, "sota_score": 11, "target_next_iter": 13,
        "gap_to_sota": 11, "sft_count": 11, "source_human_pct": 12, "source_distill_pct": 12,
        "source_synth_pct": 12, "quality_pass_rate": 13, "data_gap_estimate": 26,
        "upstream_deps": 20, "downstream_users": 20, "eval_set_valid_until": 14,
        "last_updated": 13, "status": 11, "notes": 26,
    }
    for i, h in enumerate(headers, start=1):
        ws.column_dimensions[get_column_letter(i)].width = widths.get(h, 14)

    # 冻结 + 筛选
    ws.freeze_panes = "I2"   # 冻 8 列（到 L3_name_en）
    ws.auto_filter.ref = ws.dimensions

    # 数据有效性
    dv_prio = DataValidation(type="list", formula1='"' + ",".join(PRIORITY_VALUES) + '"', allow_blank=True)
    dv_prio.add(f"{get_column_letter(prio_col)}2:{get_column_letter(prio_col)}{last_row}")
    ws.add_data_validation(dv_prio)

    eval_col = headers.index("eval_methods") + 1
    dv_eval = DataValidation(type="list", formula1='"' + ",".join(EVAL_METHOD_VALUES) + '"', allow_blank=True)
    dv_eval.add(f"{get_column_letter(eval_col)}2:{get_column_letter(eval_col)}{last_row}")
    ws.add_data_validation(dv_eval)

    status_col = headers.index("status") + 1
    dv_status = DataValidation(type="list", formula1='"' + ",".join(STATUS_VALUES) + '"', allow_blank=True)
    dv_status.add(f"{get_column_letter(status_col)}2:{get_column_letter(status_col)}{last_row}")
    ws.add_data_validation(dv_status)

    # === Sheet 2: 字段说明 ===
    ws2 = wb.create_sheet("字段说明")
    ws2.append(["字段名", "类型", "说明"])
    style_header_row(ws2, 1, 3)
    for h, t, d in CARD_HEADERS:
        ws2.append([h, t, d])
    for r in range(2, len(CARD_HEADERS) + 2):
        for c in range(1, 4):
            ws2.cell(row=r, column=c).border = BORDER
            ws2.cell(row=r, column=c).alignment = LEFT
    ws2.column_dimensions["A"].width = 26
    ws2.column_dimensions["B"].width = 14
    ws2.column_dimensions["C"].width = 70
    ws2.freeze_panes = "A2"

    # === Sheet 3: L1/L2 汇总 ===
    ws3 = wb.create_sheet("L1_L2 汇总")
    ws3.append(["L1_code", "L1 名称", "L2 数", "L3 数", "P0 数", "P1 数", "P2 数"])
    style_header_row(ws3, 1, 7)
    from collections import defaultdict
    agg = defaultdict(lambda: {"name": "", "L2": set(), "L3": 0, "P0": 0, "P1": 0, "P2": 0})
    for r in ROWS:
        l1c, l1n, l2c, l2n, l3c, _, _, _, _, prio, _ = r
        a = agg[l1c]
        a["name"] = l1n
        a["L2"].add(l2c)
        a["L3"] += 1
        a[prio] += 1
    for l1c in sorted(agg.keys()):
        a = agg[l1c]
        ws3.append([l1c, a["name"], len(a["L2"]), a["L3"], a["P0"], a["P1"], a["P2"]])
    for r in range(2, len(agg) + 2):
        for c in range(1, 8):
            ws3.cell(row=r, column=c).border = BORDER
            ws3.cell(row=r, column=c).alignment = CENTER if c != 2 else LEFT
    ws3.column_dimensions["A"].width = 10
    ws3.column_dimensions["B"].width = 36
    for col in "CDEFG":
        ws3.column_dimensions[col].width = 10
    ws3.freeze_panes = "A2"

    # === Sheet 4: 评测分层说明 ===
    ws4 = wb.create_sheet("评测分层")
    eval_rows = [
        ["方式", "适合能力", "成本", "频率", "执行方"],
        ["自动化评测（标准答案）", "OCR / Counting / Grounding (IoU) / 分类", "低", "每个 ckpt", "算力侧"],
        ["LLM-as-Judge", "Caption / 推理 / 长文本", "中", "每周", "算力侧调 GPT-4V / Gemini"],
        ["专家人评", "复杂推理 / 医疗 / 法律 / 模糊判断", "高", "每轮训练 1 次", "内部专家 5-10 人"],
        ["众测", "通用对话 / UX / badcase 挖掘", "中-高", "每月", "外包/众包平台"],
        ["业务线上回流", "退化检测", "低", "持续", "业务方"],
    ]
    for r in eval_rows:
        ws4.append(r)
    style_header_row(ws4, 1, 5)
    for r in range(2, len(eval_rows) + 1):
        for c in range(1, 6):
            ws4.cell(row=r, column=c).border = BORDER
            ws4.cell(row=r, column=c).alignment = LEFT
    widths4 = [22, 40, 8, 18, 26]
    for i, w in enumerate(widths4, start=1):
        ws4.column_dimensions[get_column_letter(i)].width = w
    ws4.freeze_panes = "A2"

    wb.save(OUT)
    print("ok ->", OUT)
    print(f"L3 rows: {n_data_rows}")
    print(f"L1: {len(agg)}; L2: {sum(len(a['L2']) for a in agg.values())}")


if __name__ == "__main__":
    main()
