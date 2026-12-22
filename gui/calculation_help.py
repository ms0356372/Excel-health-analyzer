"""唯讀計算說明，僅使用本機程式的規則與對照表。"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Callable, Mapping, Sequence

from analyses import framingham_v1 as heart
from analyses import middle_aged as ability
from analyses.interview_scoring import CARDIO_POINTS, MEASURES, RECOMMENDATIONS, WORKLOAD_POINTS, evaluate_interview
from analyses.overload_scoring import FREQUENCY, REVERSE, SEVERITY

NOT_CONFIGURED = "此分析尚未設定計算規則"


@dataclass(frozen=True)
class Guide:
    method: str
    notes: str
    details: str
    important: str = ""


def initial_key(selected: Sequence[str]) -> str:
    """The GUI supplies the checked keys in registry order."""
    return "overload" if not selected or "overload" in selected else selected[0]


def _pairs(table: Mapping) -> str:
    return "、".join(f"{answer}＝{score}" for answer, score in table.items())


def _overload() -> Guide:
    return Guide(
        important=(
            "重要（院內模板）　個人與工作平均分數先無條件捨去小數，再依整數分級。加班工時保留原值。\n"
            "例　個人 425 ÷ 6 = 70.83… → 70 分，中度。工作 425 ÷ 7 = 60.71… → 60 分，中度。"
        ),
        method=(
            "個人過勞　6 題平均取整。0～49 分輕微，50～70 分中度，71 分以上嚴重。\n"
            "工作過勞　7 題平均取整。第 7 題反向計分。0～44 分輕微，45～60 分中度，61 分以上嚴重。\n"
            "工作型態　6 題中「是」的項數。0～1 項低負荷，2～3 項中負荷，4 項以上高負荷。\n"
            "月加班工時　未滿 45 小時低負荷，45～80 小時中負荷，超過 80 小時高負荷。\n"
            "工作負荷程度　四項都能分級時，取其中最高等級。"
        ),
        notes=(
            "未提供加班欄或個別空白時按 0 小時計算，實際加班可能較高。無法辨識的工時或缺答會提示，"
            "能算的保留，無法計算的項目及相依結果留白，仍輸出 Excel。編號與填寫人使用工號。"
        ),
        details=(
            f"頻率正向（個人各題、工作第 4～6 題）\n{_pairs(FREQUENCY)}\n\n"
            f"程度正向（工作第 1～3 題）\n{_pairs(SEVERITY)}\n\n"
            f"頻率反向（工作第 7 題，陪朋友或家人的精力）\n{_pairs(REVERSE)}\n\n"
            "平均取整與工時缺欄、空白補 0 均依院內模板辦理。取整可能與直接用小數分級的結果不同。"
            "工時為負數、公式無快取或無法確認為每月小時數時，工時與相依結果留白。"
        ),
    )


def _middle_aged() -> Guide:
    levels = []
    first = 7
    for last, label, *_ in ability.LEVELS:
        levels.append(f"{first}～{last} {label}")
        first = last + 1
    return Guide(
        method=(
            "年齡優先取「年齡」欄。缺欄時，取兩個日期的前三碼，以體檢民國年減出生民國年，不判斷生日。\n"
            "七題換算後加總，依總分評估工作能力。\n" + "、".join(levels) + "。"
        ),
        notes=(
            "任一題缺分，總分、等級、意義與措施宗旨均留白。年齡無法解析時，仍保留可算的題分。"
            "疾病欄空白視為未勾選，缺少疾病欄位則第 3 題留白。"
        ),
        details=(
            "第 1 題　取答案末端的 0～10 整數。\n\n"
            f"第 2 題　體力與心力兩題換算後相加。{_pairs(ability.QUESTION2_SCORE_MAP)}。\n\n"
            "第 3 題　逐欄查找疾病關鍵字。同一格同一關鍵字只算一次。排除全形冒號後的補充文字，"
            "遇頓號「、」後恢復判讀。\n"
            f"疾病項數換算　{_pairs(ability.QUESTION3_SCORE_MAP)}、5 項以上＝{ability.calculate_question3_score(5)}。\n\n"
            f"第 4 題　疾病對工作影響\n{_pairs(ability.QUESTION4_SCORE_MAP)}。\n\n"
            f"第 5 題　請假天數，依序查找答案內的文字\n{_pairs(ability.QUESTION5_SCORE_KEYWORDS)}。\n\n"
            f"第 6 題　兩年後工作能力\n{_pairs(ability.QUESTION6_SCORE_MAP)}。\n\n"
            f"第 7 題　三題分數先相加。{_pairs(ability.QUESTION7_RAW_SCORE_MAP)}。\n"
            "合計 0～3、4～6、7～9、10～12 分，依序換算為 1、2、3、4 分。"
        ),
    )


def _bands(limits: tuple[int, ...], score: Callable, *, age: bool = False) -> str:
    """Show the actual score at each lower bound. Measurements allow decimals."""
    result = []
    for lower, upper in zip((0, *limits), (*limits, None)):
        if age:
            label = f"{lower}～{upper - 1 if upper else 100}"
        elif lower == 0:
            label = f"＜{upper}"
        elif upper is None:
            label = f"≥{lower}"
        else:
            label = f"{lower}～未滿 {upper}"
        result.append(f"{label}＝{score(lower)}")
    return "、".join(result)


def _heart_tables(sex: str) -> str:
    male = sex == "男"
    ages = (35, 40, 45, 50, 55, 60, 65, 70) if male else (35, 40, 45, 50, 55, 60)
    pressure = heart.calculate_blood_pressure_score
    risk = heart.MALE_RISK if male else heart.FEMALE_RISK
    first, last = min(risk) - 1, max(risk) + 1
    return "\n".join((
        f"【{sex}性】",
        "年齡　" + _bands(ages, lambda n: heart.calculate_age_score(sex, n), age=True),
        "收縮壓　" + _bands((130 if male else 120, 140, 160), lambda n: pressure(sex, n, 0)),
        "舒張壓　" + _bands((85 if male else 80, 90, 100), lambda n: pressure(sex, 0, n)),
        "膽固醇　" + _bands((160, 200, 240, 280) if male else (160, 200, 280),
                          lambda n: heart.calculate_cholesterol_score(sex, n)),
        "HDL-C　" + _bands((35, 45, 60) if male else (35, 45, 50, 60),
                         lambda n: heart.calculate_hdl_score(sex, n)),
        f"抽煙　無＝0、有＝{heart.calculate_smoking_score('有')}。"
        f"糖尿病　無＝0、有＝{heart.calculate_diabetes_score(sex, '有')}。",
        f"總分與十年風險　≤{first}＝{heart.calculate_total_risk(sex, first)}、"
        f"{_pairs(risk)}、≥{last}＝{heart.calculate_total_risk(sex, last)}",
        "同年齡發生率　" + _bands(ages, lambda n: heart.calculate_age_incidence(sex, n), age=True),
    ))


def _framingham() -> Guide:
    return Guide(
        method=(
            "優先用「年齡」欄，缺欄才以今年減去「出生年月」前四碼西元年。評分年齡為 0～100 歲。\n"
            "加總年齡、血壓、膽固醇、HDL-C、抽煙與糖尿病六項分數。收縮壓與舒張壓取較高分。\n"
            "依性別及總分查十年風險機率，再與同性別的同年齡發生率比較。"
        ),
        notes=(
            "任一項缺分時保留能獨立計算的欄位。血壓須有兩個數值。抽菸空白留待確認，"
            "非空白時只有「從未吸菸」算無。既往病史含「糖尿病」算有，整欄缺少則無法判定。"
        ),
        details=(
            "風險分級　未滿 10% 低度，10%～20% 中度，超過 20% 至 30% 高度，超過 30% 極高。\n"
            "比較時，<1% 按 1 減 0.000001 個百分點計算，≥27% 與 ≥53% 分別按 27% 與 53% 計算。\n\n"
            + _heart_tables("男") + "\n\n" + _heart_tables("女")
        ),
    )


def _interview() -> Guide:
    matrix = []
    for load in WORKLOAD_POINTS:
        cells = []
        for risk in (*CARDIO_POINTS, "NA"):
            result = evaluate_interview(load, risk, matched=True)
            cells.append(f"{risk} → {result.level} {result.recommendation}")
        matrix.append(load + "\n" + "　｜　".join(cells))
    measures = "\n".join(
        f"{level}　{RECOMMENDATIONS[level]}　{measure}" for level, measure in enumerate(MEASURES)
    )
    return Guide(
        important=(
            "心血管風險 NA 在面談中暫以 0 分計算，F 保留 NA 並彙整警示。NA 不代表已評估為低度。"
            "缺少工作負荷或配對失敗時無法計算面談結果。"
        ),
        method=(
            "以總表為主名冊，工號在兩份原稿各出現一次才配對。姓名或身分證號明確衝突時請人工核對。\n"
            "個人與工作平均先無條件捨去小數再分級。每次重讀月加班工時，保留小數，缺欄或空白採 0 小時。\n"
            f"工作負荷　{_pairs(WORKLOAD_POINTS)}。心血管風險　{_pairs(CARDIO_POINTS)}（極高併 2 分）。\n"
            "兩項相加得風險等級。0、1 不需面談，2 建議面談，3、4 需要面談。"
        ),
        notes=(
            "NA 暫計 0 為本報表的例外規則，實際風險可能較高。面談報表供篩檢參考，"
            "不自動作成人事或適工決定，個別適工判斷由專業人員評估。"
        ),
        details="分級矩陣（NA 欄採本報表暫計規則）\n" + "\n\n".join(matrix)
                + "\n\n健康管理措施\n" + measures,
    )


GUIDES = {
    "overload": _overload,
    "interview_recommendation": _interview,
    "middle_aged": _middle_aged,
    "framingham_v1": _framingham,
}
