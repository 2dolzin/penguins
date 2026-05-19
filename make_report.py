from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import pandas as pd
import numpy as np

doc = Document()

style = doc.styles["Normal"]
style.font.name = "Malgun Gothic"
style.font.size = Pt(11)
style._element.rPr.rFonts.set(qn("w:eastAsia"), "Malgun Gothic")

def add_heading(text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.name = "Malgun Gothic"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Malgun Gothic")
        run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    return h

def add_para(text, bold=False, italic=False):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.name = "Malgun Gothic"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Malgun Gothic")
    run.font.size = Pt(11)
    run.bold = bold
    run.italic = italic
    return p

def add_bullet(text):
    p = doc.add_paragraph(style="List Bullet")
    run = p.add_run(text)
    run.font.name = "Malgun Gothic"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Malgun Gothic")
    run.font.size = Pt(11)
    return p

# ===== Title =====
title = doc.add_heading("Penguins 데이터셋 분류 분석 보고서", 0)
for run in title.runs:
    run.font.name = "Malgun Gothic"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Malgun Gothic")
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

meta = doc.add_paragraph()
meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = meta.add_run("작성일: 2026-05-19   |   데이터: penguins.csv")
r.font.name = "Malgun Gothic"
r._element.rPr.rFonts.set(qn("w:eastAsia"), "Malgun Gothic")
r.italic = True
r.font.size = Pt(10)

doc.add_paragraph()

# ===== 1. 개요 =====
add_heading("1. 분석 개요", 1)
add_para(
    "본 보고서는 남극에 서식하는 세 종의 펭귄(Adelie, Chinstrap, Gentoo)을 대상으로 한 "
    "Palmer Penguins 데이터셋을 분석하여, 펭귄의 신체 측정값만으로 종(species)을 "
    "분류할 수 있는 머신러닝 모델을 구축하는 것을 목표로 한다."
)
add_para(
    "분석은 크게 세 단계로 진행되었다. 첫째, 데이터셋의 구조와 변수 특성을 파악하였다. "
    "둘째, 종별 분포 차이를 시각화하여 분류 가능성을 탐색하였다. "
    "셋째, 세 가지 대표적인 분류 알고리즘을 학습·비교하고 일반화 성능을 검증하였다."
)

# ===== 2. 데이터셋 =====
add_heading("2. 데이터셋 소개", 1)

df = pd.read_csv("penguins.csv")
n_total = len(df)
n_clean = len(df.dropna(subset=["bill_length_mm","bill_depth_mm","flipper_length_mm","body_mass_g","species"]))
counts = df["species"].value_counts().to_dict()

add_para(
    f"데이터셋은 총 {n_total}개의 관측치로 구성되어 있으며, 결측치를 제외한 분석 대상은 "
    f"{n_clean}마리이다. 각 펭귄에 대해 다음과 같은 변수가 기록되어 있다."
)

add_heading("2.1 변수 구성", 2)
table = doc.add_table(rows=1, cols=3)
table.style = "Light Grid Accent 1"
hdr = table.rows[0].cells
hdr[0].text = "변수명"
hdr[1].text = "타입"
hdr[2].text = "설명"
rows = [
    ("id", "식별자", "관측치 고유 번호"),
    ("species", "범주형 (타겟)", "펭귄 종 (Adelie / Chinstrap / Gentoo)"),
    ("island", "범주형", "서식 섬 (Torgersen / Biscoe / Dream)"),
    ("bill_length_mm", "수치형", "부리 길이 (mm)"),
    ("bill_depth_mm", "수치형", "부리 깊이 (mm)"),
    ("flipper_length_mm", "수치형", "지느러미 길이 (mm)"),
    ("body_mass_g", "수치형", "몸무게 (g)"),
    ("sex", "범주형", "성별 (male / female)"),
    ("year", "수치형(연도)", "관측 연도 (2007–2009)"),
]
for name, typ, desc in rows:
    row = table.add_row().cells
    row[0].text = name
    row[1].text = typ
    row[2].text = desc
for row in table.rows:
    for cell in row.cells:
        for p in cell.paragraphs:
            for run in p.runs:
                run.font.name = "Malgun Gothic"
                run._element.rPr.rFonts.set(qn("w:eastAsia"), "Malgun Gothic")
                run.font.size = Pt(10)

add_heading("2.2 종별 표본 수", 2)
add_para(
    f"Adelie {counts.get('Adelie',0)}마리, Gentoo {counts.get('Gentoo',0)}마리, "
    f"Chinstrap {counts.get('Chinstrap',0)}마리로 구성되어 있어 클래스 간 약간의 불균형이 존재한다. "
    "이를 고려하여 학습/평가 분할 시 층화 추출(stratified sampling)을 적용하였다."
)

# ===== 3. EDA =====
add_heading("3. 탐색적 데이터 분석 (EDA)", 1)
add_para(
    "분류 모델을 설계하기에 앞서, 4개의 수치형 변수(bill_length_mm, bill_depth_mm, "
    "flipper_length_mm, body_mass_g)가 종별로 어떻게 분포하는지를 확인하기 위해 "
    "pairplot(산점도 행렬)을 작성하였다."
)
add_para(
    "Pairplot은 변수의 모든 쌍에 대한 산점도를 격자 형태로 표시하며, 대각선에는 각 변수의 "
    "분포(KDE)를 보여준다. 점의 색은 펭귄의 종을 나타낸다."
)

doc.add_picture("pairplot.png", width=Inches(6.0))
cap = doc.add_paragraph()
cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = cap.add_run("그림 1. 4개 수치형 변수의 종별 pairplot")
r.italic = True
r.font.size = Pt(10)
r.font.name = "Malgun Gothic"
r._element.rPr.rFonts.set(qn("w:eastAsia"), "Malgun Gothic")

add_heading("3.1 주요 관찰", 2)
add_bullet(
    "Gentoo(주황)는 거의 모든 변수 조합에서 다른 두 종과 뚜렷이 구분된다. "
    "특히 지느러미가 길고 몸무게가 무거우며, 부리 깊이는 상대적으로 얕다."
)
add_bullet(
    "Adelie(파랑)와 Chinstrap(초록)은 몸 크기 측면에서는 비슷하지만, "
    "bill_length_mm(부리 길이) 한 변수만으로도 상당한 분리가 가능하다."
)
add_bullet(
    "bill_length_mm × bill_depth_mm 평면에서 세 종이 가장 깔끔하게 군집을 이루며, "
    "이 두 변수가 분류에 결정적 역할을 할 것으로 예상된다."
)
add_bullet(
    "대각선의 KDE를 보면 body_mass_g는 종 내 분산이 커서 단독으로는 분류 정보가 약하다."
)

# ===== 4. 방법론 =====
add_heading("4. 분류 모델링 방법론", 1)

add_heading("4.1 입력 변수 선택", 2)
add_para(
    "입력 피처로는 4개의 수치형 변수만 사용하였다: "
    "bill_length_mm, bill_depth_mm, flipper_length_mm, body_mass_g. "
    "범주형 변수인 island와 sex는 다음과 같은 이유로 제외하였다."
)
add_bullet(
    "island는 종과 거의 1:1 매칭되어(예: Gentoo는 Biscoe 섬에만 서식) "
    "정보 누수(data leakage)에 가깝게 작동하며 모델이 본질적 패턴을 학습하지 못하게 한다."
)
add_bullet(
    "sex는 종 분류 자체에 미치는 영향이 작고, 결측치가 다수 존재한다."
)
add_para(
    "또한 id(식별자)와 year(관측 연도)는 종 분류와 인과적 관계가 없으므로 입력에서 제외하였다."
)

add_heading("4.2 전처리", 2)
add_bullet("결측치가 포함된 행은 제거 (listwise deletion). 분석에 사용한 표본 수: "+str(n_clean)+"마리.")
add_bullet("학습/평가 분할: 80% / 20%, 종 비율을 유지하는 층화 추출(stratify=species) 적용, random_state=42.")
add_bullet("표준화: StandardScaler를 사용해 평균 0, 분산 1로 변환. 거리 기반 모델(KNN)과 선형 모델(Logistic Regression)에 적용. 트리 기반 모델(Random Forest)에는 적용하지 않음.")

add_heading("4.3 비교 모델", 2)
add_para("성능과 해석성의 균형을 위해 서로 다른 가정에 기반한 세 가지 모델을 비교하였다.")
add_bullet("Logistic Regression — 선형 결정 경계, 가장 단순하고 해석이 용이한 베이스라인.")
add_bullet("K-Nearest Neighbors (k=5) — 비모수, 지역적 분포에 따라 분류하는 거리 기반 모델.")
add_bullet("Random Forest (n_estimators=200) — 비선형 결정 경계를 학습하는 앙상블 모델로, 피처 중요도 제공.")

add_heading("4.4 평가 지표", 2)
add_bullet("Test Accuracy: 20% 테스트셋에서의 정확도.")
add_bullet("5-fold Cross-Validation Accuracy: 전체 데이터에 대한 일반화 성능 추정.")
add_bullet("Confusion Matrix: 어떤 종을 어떤 종으로 잘못 분류했는지 시각화.")
add_bullet("Classification Report: 클래스별 precision, recall, f1-score.")

# ===== 5. 결과 =====
add_heading("5. 실험 결과", 1)

add_heading("5.1 모델별 정확도 비교", 2)
result_table = doc.add_table(rows=1, cols=3)
result_table.style = "Light Grid Accent 1"
hdr = result_table.rows[0].cells
hdr[0].text = "모델"
hdr[1].text = "Test Accuracy"
hdr[2].text = "5-fold CV Accuracy"
for name, acc, cv in [
    ("Logistic Regression", "1.000", "0.991"),
    ("KNN (k=5)", "1.000", "0.991"),
    ("Random Forest", "1.000", "0.980"),
]:
    row = result_table.add_row().cells
    row[0].text = name
    row[1].text = acc
    row[2].text = cv
for row in result_table.rows:
    for cell in row.cells:
        for p in cell.paragraphs:
            for run in p.runs:
                run.font.name = "Malgun Gothic"
                run._element.rPr.rFonts.set(qn("w:eastAsia"), "Malgun Gothic")
                run.font.size = Pt(10)

add_para(
    "세 모델 모두 테스트셋(69마리)에서 완벽한 정확도(100%)를 달성하였다. "
    "다만 단일 분할에서의 정확도는 데이터 분할에 따라 변동할 수 있으므로, "
    "보다 신뢰할 수 있는 일반화 성능 지표인 5-fold cross-validation으로 비교하면 "
    "Logistic Regression과 KNN이 약 99.1%로 가장 높았으며, Random Forest는 97.95%로 "
    "약간 낮았다. 이는 데이터셋의 종 간 경계가 거의 선형에 가깝기 때문에 "
    "단순한 모델이 오히려 더 잘 일반화한다는 사실을 시사한다.",
)

add_heading("5.2 Confusion Matrix", 2)
add_para(
    "각 모델의 테스트셋에 대한 confusion matrix는 다음 그림과 같다. "
    "대각선에 모든 표본이 위치하므로 오분류가 전혀 발생하지 않았음을 확인할 수 있다."
)
doc.add_picture("confusion.png", width=Inches(6.5))
cap = doc.add_paragraph()
cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = cap.add_run("그림 2. 세 모델의 confusion matrix")
r.italic = True
r.font.size = Pt(10)
r.font.name = "Malgun Gothic"
r._element.rPr.rFonts.set(qn("w:eastAsia"), "Malgun Gothic")

add_heading("5.3 피처 중요도 (Random Forest)", 2)
add_para(
    "Random Forest로부터 추출한 피처 중요도는 다음과 같다. "
    "이는 EDA 단계에서 관찰한 패턴과 일치한다."
)
imp_table = doc.add_table(rows=1, cols=2)
imp_table.style = "Light Grid Accent 1"
hdr = imp_table.rows[0].cells
hdr[0].text = "피처"
hdr[1].text = "중요도"
for name, val in [
    ("bill_length_mm", "0.404"),
    ("flipper_length_mm", "0.301"),
    ("bill_depth_mm", "0.219"),
    ("body_mass_g", "0.076"),
]:
    row = imp_table.add_row().cells
    row[0].text = name
    row[1].text = val
for row in imp_table.rows:
    for cell in row.cells:
        for p in cell.paragraphs:
            for run in p.runs:
                run.font.name = "Malgun Gothic"
                run._element.rPr.rFonts.set(qn("w:eastAsia"), "Malgun Gothic")
                run.font.size = Pt(10)

add_para(
    "부리 길이(bill_length_mm)가 단일 변수로서 가장 큰 분류 기여도를 보였으며, "
    "지느러미 길이(flipper_length_mm)와 부리 깊이(bill_depth_mm)가 그 뒤를 이었다. "
    "반면 몸무게(body_mass_g)는 종 내 개체 차이가 커서 분류 기여도가 가장 낮았다.",
)

# ===== 6. 논의 =====
add_heading("6. 논의 및 결론", 1)

add_heading("6.1 결론", 2)
add_para(
    "네 가지 신체 측정값만으로 펭귄의 종을 99% 이상의 정확도로 분류할 수 있음을 확인하였다. "
    "Logistic Regression이라는 가장 단순한 선형 모델이 가장 성능이 우수했다는 점은, "
    "본 데이터셋에서 종 간 경계가 본질적으로 선형 분리 가능(linearly separable)에 "
    "가까움을 시사한다. 따라서 실무 적용 시에도 해석성과 단순성 측면에서 "
    "Logistic Regression을 권장한다."
)

add_heading("6.2 한계점", 2)
add_bullet(
    "표본 수가 342마리로 적어, 더 다양한 환경/연도의 데이터를 추가했을 때도 "
    "동일한 성능이 유지되는지는 검증이 필요하다."
)
add_bullet(
    "결측치를 단순 제거하는 방식을 사용했으나, 실 적용 환경에서는 평균 대치 등 "
    "결측치 처리 전략을 별도로 평가할 필요가 있다."
)
add_bullet(
    "본 분석은 세 종에 한정되었으며, 새로운 종이 등장할 경우 재학습이 필요하다."
)

add_heading("6.3 향후 과제", 2)
add_bullet("결정 경계를 2차원으로 시각화하여 모델 동작을 직관적으로 검증.")
add_bullet("범주형 변수(island, sex)를 포함한 확장 모델과의 성능 비교.")
add_bullet("새로운 관측치에 대한 예측 파이프라인 구축 및 배포.")

# ===== Appendix =====
add_heading("부록. 사용 환경 및 코드", 1)
add_bullet("언어: Python 3")
add_bullet("주요 라이브러리: pandas, numpy, matplotlib, seaborn, scikit-learn")
add_bullet("EDA 코드: pairplot.py")
add_bullet("분류 모델 코드: classify.py")

doc.save("Penguins_분류분석_보고서.docx")
print("Saved: Penguins_분류분석_보고서.docx")
