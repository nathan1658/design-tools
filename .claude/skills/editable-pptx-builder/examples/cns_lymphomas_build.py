#!/usr/bin/env python3
"""
cns_lymphomas_build.py — a complete 25-slide editable PPTX build using the
`swisslib` library.

This is the original deck the skill grew out of: a bilingual EN/中文 radiology
talk (CNS Lymphomas — A Great Mimicker on MRI, by CP Yu, HKSH). It uses every
layout pattern documented in references/layouts.md and serves as a working
reference for new builds.

To run: place this file in a directory that has an `images/` folder containing
slide images named `slideNN_imgNNN.{jpg,png}`. Then:

    python3 cns_lymphomas_build.py

Set `ALL_LIGHT = True` at the top to force every slide onto the light theme.

The companion validator is `scripts/render_check.py`:

    python3 ../scripts/render_check.py cns-lymphomas-swiss.pptx
    open /tmp/swiss_contact.png
"""
import os, sys

# Add the skill's scripts/ to the import path so this example works standalone.
_HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(_HERE), "scripts"))

from swisslib import *
from PIL import Image

ALL_LIGHT = False   # set True to force every slide onto the light theme

# Override theme helpers when ALL_LIGHT is on. Keeps every slide light without
# changing any of the per-slide invert=True flags below.
if ALL_LIGHT:
    import swisslib as _sl
    _orig_new = _sl.new_slide
    _sl.new_slide = lambda prs, invert=False: _orig_new(prs, invert=False)
    _sl.fg = lambda inv: BLACK
    _sl.zhc = lambda inv: ZH_W
    _sl.panel = lambda inv: RGBColor(0xED, 0xED, 0xED)
    # rebind module-level functions used by other helpers
    fg, zhc, panel, new_slide = _sl.fg, _sl.zhc, _sl.panel, _sl.new_slide


prs = new_presentation()
IMG = os.path.join(os.path.dirname(_HERE) if not os.path.isdir("images") else ".", "images")

CASE = ("Case Files · The Mimicker", "病例集 · 伪装者")
TECH = ("Technique · Stereotactic Biopsy", "技术 · 立体定向活检")
FOOT_LEFT  = "CNS Lymphomas — A Great Mimicker on MRI"
FOOT_RIGHT = "CP Yu · HKSH"


# ===== 01 COVER =====
s = new_slide(prs, invert=True); header(s, True, "Neuroradiology · Grand Round", "神经放射学 · 大查房", 1, total=25)
CFG, CZH = fg(True), zhc(True)
kicker(s, MX, 1.55, 8, "The Great Imitator", "伟大的模仿者", True)
textbox(s, MX, 1.86, 11, 1.2, [{"runs": [{"t": "CNS Lymphomas", "sz": 58, "b": True, "c": CFG}], "line": 1.0}])
rect(s, MX, 3.18, 3.4, 0.06, RED)
textbox(s, MX, 3.40, 11, 0.9, [{"runs": [{"t": "中枢神经系统淋巴瘤", "sz": 33, "b": True, "c": CFG, "zh": True}], "line": 1.1}])
textbox(s, MX, 4.36, 11, 0.4, [{"runs": [{"t": "A great mimicker of diverse pathologies on MRI", "sz": 16, "c": CFG}]}])
textbox(s, MX, 4.74, 11, 0.4, [{"runs": [{"t": "MRI 上多种病变的伪装大师", "sz": 13, "c": CZH, "zh": True}]}])
textbox(s, MX, 5.55, 11, 0.7, [
    {"runs": [{"t": "CP YU — HONG KONG SANATORIUM & HOSPITAL", "sz": 9, "b": True, "c": CFG, "spc": 0.7}]},
    {"runs": [{"t": "CP Yu — 香港养和医院", "sz": 10, "c": CFG, "zh": True}], "sb": 3},
])
footer(s, True, left=FOOT_LEFT, right="Suzhou · 2026")


# ===== 02 TEXT_2COL — What is CNS Lymphoma =====
s = new_slide(prs); header(s, False, "Background · The Disease", "背景 · 疾病本身", 2, total=25)
y = kicker(s, MX, Y_TOP, 9, "Pathology & Classification", "病理与分类", False)
y = h1(s, MX, y, 11, "What is CNS lymphoma", "什么是中枢神经系统淋巴瘤", False)
y = para(s, MX, y + 0.12, 10, "95% belong to the diffuse large B-cell type.",
         "95% 属于弥漫大 B 细胞类型。", False, lead=True)
gy = y + 0.34
xa, wa = gspan(1, 7); xb, wb = gspan(7, 13)
ya = lab(s, xa, gy, wa, "Primary", "原发性", False)
bullets(s, xa, ya, wa, [
    ("Brain, meninges, spinal cord and eyes", "脑、脑膜、脊髓与眼"),
    ("Accounts for ~2% of all brain tumours", "约占颅内肿瘤的 2%"),
    ("Seen in both immuno-competent and immuno-compromised patients", "可见于免疫功能正常及免疫功能低下的患者"),
], False)
yb = lab(s, xb, gy, wb, "Secondary", "继发性", False)
bullets(s, xb, yb, wb, [
    ("Systemic disease reaching the CNS", "全身性疾病累及中枢神经系统"),
    ("Lymph nodes, testes, bone marrow", "淋巴结、睾丸、骨髓"),
    ("Intravascular, skin, breast and others", "血管内、皮肤、乳腺等"),
], False)
footer(s, False, left=FOOT_LEFT, right=FOOT_RIGHT)


# ===== 03 TEXT_2COL — A Changing Scenario (dark) =====
s = new_slide(prs, invert=True); header(s, True, "Background · The Disease", "背景 · 疾病本身", 3, total=25)
y = kicker(s, MX, Y_TOP, 9, "Why It Matters Now", "当下的意义", True)
y = h1(s, MX, y, 11, "A changing scenario", "正在改变的格局", True)
gy = y + 0.30
xa, wa = gspan(1, 7); xb, wb = gspan(7, 13)
ya = lab(s, xa, gy, wa, "Rising incidence, better outcomes", "发病率上升，预后改善", True)
bullets(s, xa, ya, wa, [
    ("Increasing incidence in immune-competent patients, especially the older age group", "免疫功能正常者发病率上升，尤以老年人群为著"),
    ("Prognosis dramatically improved — beyond 5-year survival is now possible", "预后显著改善——五年以上生存已成为可能"),
], True)
yb = lab(s, xb, gy, wb, "An expanding toolkit", "不断扩展的治疗手段", True)
bullets(s, xb, yb, wb, [
    ("High-dose methotrexate, plus targeted and immunotherapy", "大剂量甲氨蝶呤，联合靶向治疗与免疫治疗"),
    ("Autologous stem cell transplant", "自体干细胞移植"),
    ("CAR-T therapy", "CAR-T 细胞治疗"),
], True)
callout(s, MX, 5.55, 10.4,
        "Early diagnosis is the key — yet delayed diagnosis and treatment remain common.",
        "早期诊断是关键——然而诊断与治疗的延误依然普遍。", "The central problem · 核心问题", True)
footer(s, True, left=FOOT_LEFT, right=FOOT_RIGHT)


# ===== 04 NUM4 — Delay in Diagnosis =====
s = new_slide(prs); header(s, False, "Background · The Problem", "背景 · 问题所在", 4, total=25)
y = kicker(s, MX, Y_TOP, 9, "Where It Goes Wrong", "问题出在哪里", False)
y = h1(s, MX, y, 11, "Delay in diagnosis", "诊断的延误", False)
ny = y + 0.40
cols = [gspan(1,4), gspan(4,7), gspan(7,10), gspan(10,13)]
data4 = [
    ("01","Low index of suspicion","警惕性不足","CNS lymphoma is simply not considered","根本未将中枢神经系统淋巴瘤纳入考虑"),
    ("02","Imaging-led treatment","仅凭影像即行治疗","Initial treatment based on neuro-imaging alone","仅依据神经影像便开始初始治疗"),
    ("03","Biopsy after steroids","类固醇后才活检","Steroids given first — the yield of biopsy is lost","先用类固醇——活检阳性率随之丧失"),
    ("04","No neurosurgical support","缺乏神经外科支持","Lack of expert neurosurgical access","缺乏专业神经外科的支持"),
]
for (cx, cw), d in zip(cols, data4):
    numbox(s, cx, ny, cw, *d, inv=False)
footer(s, False, left=FOOT_LEFT, right=FOOT_RIGHT)


# ===== 05 MIMICS6 — Low Index of Suspicion (dark) =====
s = new_slide(prs, invert=True); header(s, True, "Background · The Problem", "背景 · 问题所在", 5, total=25)
y = kicker(s, MX, Y_TOP, 11, "Mistaken For Everything Else", "被误认为其它一切", True)
y = h1(s, MX, y, 11, "Low index of suspicion", "警惕性不足", True)
y = para(s, MX, y + 0.10, 10.6,
         "Presumed brain metastases on a history of treated cancer — or a deceptive appearance on conventional MRI.",
         "因既往肿瘤病史而被臆断为脑转移瘤——或在常规 MRI 上呈现迷惑性表现。", True)
r1 = y + 0.26
m = [("01","High-grade glioma","高级别胶质瘤"),("02","Encephalitis","脑炎"),("03","Meningioma","脑膜瘤"),
     ("04","Brain abscess","脑脓肿"),("05","Multiple sclerosis","多发性硬化"),("06","Non-specific non-enhancing change","非特异性无强化改变")]
tcols = [gspan(1,5), gspan(5,9), gspan(9,13)]
for i, mm in enumerate(m):
    cx, cw = tcols[i % 3]
    ry = r1 if i < 3 else r1 + 1.02
    numbox(s, cx, ry, cw, mm[0], mm[1], mm[2], inv=True)
para(s, MX, r1 + 2.05, 10.6,
     "And a pseudo-response after steroids or radiation therapy hides the disease further.",
     "类固醇或放疗后的假性缓解，更进一步掩盖了疾病。", True)
footer(s, True, left=FOOT_LEFT, right=FOOT_RIGHT)


# ===== SPLIT case slides (helper for the eight similar slides) =====
def split(page, inv, sec, k_en, k_zh, t_en, t_zh, b_en, b_zh, c_en, c_zh, c_src, img, cap_en, cap_zh):
    s = new_slide(prs, invert=inv); header(s, inv, sec[0], sec[1], page, total=25)
    lx, lw = gspan(1, 6)
    y = kicker(s, lx, 1.30, lw, k_en, k_zh, inv)
    y = h1(s, lx, y, lw, t_en, t_zh, inv, en_sz=27, zh_sz=17)
    y = para(s, lx, y + 0.16, lw, b_en, b_zh, inv)
    callout(s, lx, y + 0.34, lw, c_en, c_zh, c_src, inv)
    ix, iw = gspan(7, 13)
    figure(s, ix, 1.45, iw, 4.45, os.path.join(IMG, img), cap_en, cap_zh, inv)
    footer(s, inv, left=FOOT_LEFT, right=FOOT_RIGHT)


split(6, False, CASE, "Case 01", "病例 01",
      "Reported as brain metastasis", "报告为脑转移瘤",
      "A lady with previously treated cancer of the tonsils and peritoneum.",
      "一位既往接受过扁桃体癌及腹膜癌治疗的女性患者。",
      "A prior cancer history anchors the radiologist — metastasis becomes the default read.",
      "既往肿瘤病史先入为主——转移瘤成了默认的判读。", "The pull of the known · 已知诊断的牵引",
      "slide06_img004.png", "MRI · presumed metastasis", "MRI · 臆断为转移瘤")

split(7, True, CASE, "Case 01 · Revisited", "病例 01 · 再回顾",
      "It was lymphoma", "其实是淋巴瘤",
      "Biopsy: B-cell lymphoma.", "活检：B 细胞淋巴瘤。",
      "Retrospective review of the DWI showed marked restricted diffusion (++) — the clue was there all along.",
      "回顾性复阅 DWI 见明显弥散受限（++）——线索一直都在。", "Diffusion-weighted imaging · 弥散加权成像",
      "slide07_img005.png", "DWI · restricted diffusion ++", "DWI · 弥散受限 ++")


# ===== WIDE montage slides (8, 9, 12) =====
def wide(page, inv, k_en, k_zh, t_en, t_zh, b_en, b_zh, img, cap_en, cap_zh):
    s = new_slide(prs, invert=inv); header(s, inv, CASE[0], CASE[1], page, total=25)
    y = kicker(s, MX, Y_TOP, 11, k_en, k_zh, inv)
    y = h1(s, MX, y, 11, t_en, t_zh, inv)
    y = para(s, MX, y + 0.10, 10.8, b_en, b_zh, inv)
    iw, ih = Image.open(os.path.join(IMG, img)).size
    box_h = 2.95
    box_w = min(CONTENT_W, box_h * (iw / ih) + 0.4)
    figure(s, MX + (CONTENT_W - box_w) / 2, y + 0.30, box_w, box_h,
           os.path.join(IMG, img), cap_en, cap_zh, inv)
    footer(s, inv, left=FOOT_LEFT, right=FOOT_RIGHT)


wide(8, False, "Case 02", "病例 02", "Reported as glioblastoma", "报告为胶质母细胞瘤",
     "Stereotactic biopsy: lymphoma. Resection was not contemplated — not necessary, and indeed harmful.",
     "立体定向活检：淋巴瘤。未考虑切除——既无必要，实则有害。",
     "slide08_img006.png", "MRI montage · presumed high-grade glioma", "MRI 拼图 · 臆断为高级别胶质瘤")

wide(9, True, "Case 03", "病例 03", "Paraventricular enhancing lesion", "脑室旁强化病灶",
     "Stereotactic biopsy: lymphoma.", "立体定向活检：淋巴瘤。",
     "slide09_img007.png", "MRI montage · paraventricular enhancement", "MRI 拼图 · 脑室旁强化")


# ===== 10 SPLIT =====
split(10, False, CASE, "Case 04", "病例 04",
      "Bilateral basal ganglia lesions", "双侧基底节病灶",
      "Bilateral non-enhancing basal ganglia lesions.", "双侧无强化的基底节病灶。",
      "Non-enhancing and symmetrical — easily read as a metabolic or demyelinating process. Stereotactic biopsy: lymphoma.",
      "无强化且对称——易被判读为代谢性或脱髓鞘病变。立体定向活检：淋巴瘤。",
      "Non-enhancement is not reassurance · 无强化并非安心的理由",
      "slide10_img008.jpg", "MRI · bilateral basal ganglia", "MRI · 双侧基底节")


# ===== IMG2_TEXT slides (11, 13, 17, 20) =====
def img2(page, inv, sec, k_en, k_zh, t_en, t_zh, b_en, b_zh, im1, c1e, c1z, im2, c2e, c2z, img_h=2.85):
    s = new_slide(prs, invert=inv); header(s, inv, sec[0], sec[1], page, total=25)
    y = kicker(s, MX, Y_TOP, 11, k_en, k_zh, inv)
    y = h1(s, MX, y, 11, t_en, t_zh, inv)
    if b_en:
        y = para(s, MX, y + 0.10, 10.8, b_en, b_zh, inv)
    iy = y + 0.30
    x1, w1 = gspan(1, 7); x2, w2 = gspan(7, 13)
    figure(s, x1, iy, w1, img_h, os.path.join(IMG, im1), c1e, c1z, inv)
    figure(s, x2, iy, w2, img_h, os.path.join(IMG, im2), c2e, c2z, inv)
    footer(s, inv, left=FOOT_LEFT, right=FOOT_RIGHT)


img2(11, True, CASE, "Case 05", "病例 05", "Reported as encephalitis", "报告为脑炎",
     "Rapid clinical progression with MRI reported as encephalitis. Stereotactic biopsy of the left temporal lesion: lymphoma. Early high-dose methotrexate brought marked clinical improvement.",
     "临床迅速进展，MRI 报告为脑炎。左颞病灶立体定向活检：淋巴瘤。早期大剂量甲氨蝶呤带来显著的临床改善。",
     "slide01_img002.png", "MRI · presumed encephalitis", "MRI · 臆断为脑炎",
     "slide11_img009.png", "Left temporal lesion · biopsied", "左颞病灶 · 已活检", img_h=2.6)

wide(12, False, "Case 06", "病例 06", "Reported as meningioma", "报告为脑膜瘤",
     "A dural-based tumour causing cortical blindness. Excisional biopsy: lymphoma.",
     "一例基底位于硬膜的肿瘤，导致皮质盲。切除活检：淋巴瘤。",
     "slide12_img010.png", "MRI montage · dural-based mass", "MRI 拼图 · 硬膜来源肿块")

img2(13, True, CASE, "Case 07", "病例 07", "Bilateral deep cerebellar lesions", "双侧小脑深部病灶",
     "F/85 with brainstem compression. Ten years earlier, in 2016: nasal large B-cell lymphoma, with complete response after chemotherapy.",
     "女性，85 岁，伴脑干受压。十年前（2016 年）：鼻腔大 B 细胞淋巴瘤，化疗后完全缓解。",
     "slide13_img011.png", "MRI · deep cerebellar lesions", "MRI · 小脑深部病灶",
     "slide13_img012.png", "MRI · brainstem compression", "MRI · 脑干受压", img_h=2.7)


# ===== 14, 15, 16 SPLIT =====
split(14, False, CASE, "Case 07 · Outcome", "病例 07 · 转归",
      "Too risky to biopsy", "活检风险过高",
      "Treated by palliative radiotherapy.", "采用姑息性放疗。",
      "When the lesion cannot be safely sampled, the diagnosis rests on history and pattern — and treatment proceeds without tissue.",
      "当病灶无法安全取样时，诊断只能依赖病史与影像模式——治疗在没有组织学的情况下进行。",
      "One month after radiotherapy · 放疗后一个月",
      "slide14_img013.png", "MRI · 1 month after RT", "MRI · 放疗后 1 个月")

split(15, True, ("Case Files · Treatment on Imaging Alone", "病例集 · 仅凭影像的治疗"),
      "Case 08", "病例 08", "Presumed trigeminal schwannoma", "臆断为三叉神经鞘瘤",
      "Left facial numbness, presumed due to a trigeminal nerve schwannoma.",
      "左侧面部麻木，臆断为三叉神经鞘瘤所致。",
      "Treated by stereotactic radiosurgery — with an excellent early response. The imaging diagnosis was never questioned.",
      "采用立体定向放射外科治疗——早期反应良好。影像诊断从未受到质疑。",
      "Treatment without tissue · 没有组织学的治疗",
      "slide15_img014.png", "MRI · presumed schwannoma", "MRI · 臆断为神经鞘瘤")

split(16, False, ("Case Files · Treatment on Imaging Alone", "病例集 · 仅凭影像的治疗"),
      "Case 08 · Two Years Later", "病例 08 · 两年之后",
      "Then came facial palsy", "随后出现面瘫",
      "A progressive IAM lesion involving the facial canal, then the CP angle. Biopsy now showed lymphoma.",
      "内听道病灶进行性进展，累及面神经管，继而桥小脑角。此次活检显示为淋巴瘤。",
      "Excellent response to chemotherapy — but the facial palsy persisted. Treatment had been delayed by two years.",
      "对化疗反应良好——但面瘫持续存在。治疗已被延误两年。",
      "The cost of a delayed diagnosis · 诊断延误的代价",
      "slide16_img015.png", "MRI · progressive IAM lesion", "MRI · 进行性内听道病灶")

img2(17, True, CASE, "Case 09", "病例 09", "Large epidural mass at C3–C6", "C3–C6 巨大硬膜外肿块",
     "Causing tetraparesis. Biopsy before steroids: lymphoma. Resection was not contemplated. High-dose steroids immediately after biopsy reversed the impending cord damage.",
     "导致四肢轻瘫。类固醇使用前活检：淋巴瘤。未考虑切除。活检后立即给予大剂量类固醇，逆转了濒临发生的脊髓损伤。",
     "slide17_img016.png", "MRI · epidural mass, C3–C6", "MRI · 硬膜外肿块，C3–C6",
     "slide17_img017.png", "MRI · cord compression", "MRI · 脊髓受压", img_h=2.45)


# ===== 18 GOLD STANDARD (NUM3, dark, big headline) =====
s = new_slide(prs, invert=True); header(s, True, TECH[0], TECH[1], 18, total=25)
y = kicker(s, MX, 1.30, 11, "The Answer to the Mimicker", "应对伪装者的答案", True)
y = h1(s, MX, y, 12, "Stereotactic biopsy is the gold standard", "立体定向活检是金标准", True, en_sz=34, zh_sz=22)
gy = y + 0.55
g3 = [gspan(1,5), gspan(5,9), gspan(9,13)]
gold = [
    ("01","Avoid steroids","避免使用类固醇","Unless there is life-threatening herniation","除非存在危及生命的脑疝"),
    ("02","Frame or frameless","有框架或无框架","Either approach, chosen to fit the target","两种入路皆可，依靶点而定"),
    ("03","Plan the trajectory","规划进针路径","Target, entry and trajectory for the highest yield and the avoidance of bleeding","规划靶点、入点与路径，以获最高诊断阳性率并避免出血"),
]
for (cx, cw), d in zip(g3, gold):
    numbox(s, cx, gy, cw, *d, inv=True)
footer(s, True, left=FOOT_LEFT, right=FOOT_RIGHT)


# ===== IMG2_BIG slides (19, 22) =====
def img2big(page, inv, k_en, k_zh, t_en, t_zh, im1, c1e, c1z, im2, c2e, c2z):
    s = new_slide(prs, invert=inv); header(s, inv, TECH[0], TECH[1], page, total=25)
    y = kicker(s, MX, Y_TOP, 11, k_en, k_zh, inv)
    y = h1(s, MX, y, 11, t_en, t_zh, inv)
    iy = y + 0.34
    ih = Y_BOT - iy - 0.40
    x1, w1 = gspan(1, 7); x2, w2 = gspan(7, 13)
    figure(s, x1, iy, w1, ih, os.path.join(IMG, im1), c1e, c1z, inv)
    figure(s, x2, iy, w2, ih, os.path.join(IMG, im2), c2e, c2z, inv)
    footer(s, inv, left=FOOT_LEFT, right=FOOT_RIGHT)


img2big(19, False, "Frame-Based Biopsy", "有框架活检", "A lost art?", "一门正在失传的技艺？",
        "slide19_img018.jpg", "Frame & arc system", "框架与弧形导向系统",
        "slide19_img020.jpg", "In the operating room", "手术室中")

img2(20, True, TECH, "When the Frame Wins", "框架的优势所在",
     "Preferred for small & deep targets", "小而深的靶点首选",
     "Frame-based stereotactic biopsy gives the rigidity and precision that small, deep-seated lesions demand.",
     "有框架立体定向活检，提供小而深在病灶所需的刚性与精度。",
     "slide20_img021.jpg", "Trajectory planning", "路径规划",
     "slide10_img008.jpg", "A small, deep target", "一个小而深的靶点", img_h=2.7)


# ===== 21 IMG1 =====
s = new_slide(prs); header(s, False, TECH[0], TECH[1], 21, total=25)
y = kicker(s, MX, Y_TOP, 11, "In Practice", "实际操作", False)
y = h1(s, MX, y, 11, "Frame-based setup", "有框架的安装", False)
iy = y + 0.34
ih = Y_BOT - iy - 0.40
iw_, ih_ = Image.open(os.path.join(IMG, "slide21_img022.jpg")).size
bw = min(CONTENT_W, ih * (iw_ / ih_) + 0.3)
figure(s, MX + (CONTENT_W - bw) / 2, iy, bw, ih,
       os.path.join(IMG, "slide21_img022.jpg"),
       "Frame-based stereotactic biopsy", "有框架立体定向活检", False)
footer(s, False, left=FOOT_LEFT, right=FOOT_RIGHT)

img2big(22, True, "Target & Trajectory", "靶点与路径", "Planning the approach", "规划进针路径",
        "slide22_img023.jpg", "Entry & trajectory", "入点与路径",
        "slide22_img024.jpg", "Target selection", "靶点选择")


# ===== 23 NEEDLE (custom: bullets left + portrait image right + strip image bottom) =====
s = new_slide(prs); header(s, False, TECH[0], TECH[1], 23, total=25)
lx, lw = gspan(1, 8)
y = kicker(s, lx, Y_TOP, lw, "The Needle", "活检针", False)
y = h1(s, lx, y, lw, "2.1 mm side-cut needle", "2.1 毫米侧切活检针", False, en_sz=27, zh_sz=17)
bullets(s, lx, y + 0.18, lw, [
    ("Vacuum-assisted side-cut biopsy needle", "真空辅助侧切活检针"),
    ("Close the window during entry and exit", "进针与退针时关闭取样窗"),
    ("Apply minimal suction; avoid multiple passes", "施加最小负压；避免多次穿刺"),
    ("If bleeding — irrigate, and keep the needle in place longer", "若出血——冲洗，并将活检针在原位停留更久"),
], False)
rx, rw = gspan(8, 13)
figure(s, rx, Y_TOP, rw, 3.55, os.path.join(IMG, "slide23_img025.jpg"),
       "2.1 mm side-cut needle", "2.1 毫米侧切针", False)
iw_, ih_ = Image.open(os.path.join(IMG, "slide23_img026.png")).size
sh_ = 0.95
sw_ = min(CONTENT_W, sh_ * (iw_ / ih_) + 0.2)
figure(s, MX, 5.05, sw_, sh_, os.path.join(IMG, "slide23_img026.png"),
       "Side-cut window · sequence", "侧切窗 · 操作序列", False)
footer(s, False, left=FOOT_LEFT, right=FOOT_RIGHT)


# ===== 24 SUMMARY_2x2 =====
s = new_slide(prs, invert=True); header(s, True, "Summary", "小结", 24, total=25)
y = kicker(s, MX, Y_TOP, 11, "What to Carry Home", "带走的要点", True)
y = h1(s, MX, y, 11, "Summary", "小结", True)
ny = y + 0.34
xa, wa = gspan(1, 7); xb, wb = gspan(7, 13)
sm = [
    ("01","A diverse mimicker","一个多变的伪装者","CNS lymphoma can imitate a wide variety of CNS lesions","中枢神经系统淋巴瘤可模仿种类繁多的中枢神经系统病变"),
    ("02","MRI alerts, not diagnoses","MRI 用以警示，而非确诊","Imaging features may raise the alert — but are not diagnostic","影像学特征可提高警惕——但不能确立诊断"),
    ("03","Think twice before steroids","用类固醇前三思","Especially when the presumed diagnosis is glioma, metastasis, demyelination or encephalitis","尤其当臆断诊断为胶质瘤、转移瘤、脱髓鞘或脑炎时"),
    ("04","Suspicion, then tissue","先怀疑，后取组织","A high index of suspicion plus stereotactic biopsy with neuropathology support in a centre of excellence are the keys to success","高度的警惕，加上在专科中心进行、并有神经病理支持的立体定向活检，是成功的关键"),
]
numbox(s, xa, ny, wa, *sm[0], inv=True)
numbox(s, xb, ny, wb, *sm[1], inv=True)
numbox(s, xa, ny + 1.95, wa, *sm[2], inv=True)
numbox(s, xb, ny + 1.95, wb, *sm[3], inv=True)
footer(s, True, left=FOOT_LEFT, right=FOOT_RIGHT)


# ===== 25 CLOSE — Thank You =====
s = new_slide(prs, invert=True); header(s, True, "End", "结束", 25, total=25)
CFG, CZH = fg(True), zhc(True)
lx, lw = gspan(1, 7)
y = kicker(s, lx, 1.7, lw, "End of Talk", "演讲结束", True)
textbox(s, lx, y + 0.05, lw, 1.0, [{"runs": [{"t": "Thank you", "sz": 50, "b": True, "c": CFG}]}])
textbox(s, lx, y + 1.05, lw, 0.8, [{"runs": [{"t": "谢谢", "sz": 32, "b": True, "c": CFG, "zh": True}]}])
rect(s, lx, y + 1.85, 1.5, 0.055, RED)
textbox(s, lx, y + 2.10, lw, 0.7, [
    {"runs": [{"t": "CP YU — HONG KONG SANATORIUM & HOSPITAL", "sz": 9, "b": True, "c": CFG, "spc": 0.7}]},
    {"runs": [{"t": "CP Yu — 香港养和医院", "sz": 10, "c": CFG, "zh": True}], "sb": 3},
])
rx, rw = gspan(7, 13)
figure(s, rx, 1.45, rw, 4.4, os.path.join(IMG, "slide25_img027.jpg"),
       "Sunrise from The Peak · 2022", "山顶日出 · 2022", True)
footer(s, True, left=FOOT_LEFT, right="Suzhou · 2026")


out = "cns-lymphomas-swiss-light.pptx" if ALL_LIGHT else "cns-lymphomas-swiss.pptx"
prs.save(out)
print(f"saved {out}  ·  {len(prs.slides._sldIdLst)} slides")
