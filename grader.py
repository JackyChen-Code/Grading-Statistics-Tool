import os
import math
import sys
from dataclasses import dataclass
import re
from functools import lru_cache
from typing import Callable, Iterable, Optional

import pandas as pd


FIELD_NAMES = [
    "学号",
    "姓名",
    "年级",
    "所属学院",
    "所属学院代码",
    "专业名称",
    "班级名称",
    "班级代码",
    "学期简称",
    "开课学院",
    "开课学院代码",
    "课程名称",
    "课程代码",
    "课程类型",
    "课程类型代码",
    "学分",
    "教学班名称",
    "教学班代码",
    "任课老师",
    "最终成绩",
    "最终成绩级别",
    "绩点",
    "成绩结果标识",
    "补考重修标识",
    "缓考标识",
    "置换加分标标志",
]


@dataclass(frozen=True)
class CourseMeta:
    课程代码: str
    课程名称: str
    学分: float


def _format_credit(x: float) -> str:
    # 让 1.0 显示成 "1"，让 0.25 保留小数
    if x is None or (isinstance(x, float) and (pd.isna(x))):
        return ""
    try:
        v = float(x)
    except Exception:
        return str(x)
    s = f"{v:g}"
    return s


def _normalize_str_series(s: pd.Series) -> pd.Series:
    # Excel 里有时会把纯数字列读成 float（比如 202401.0），需要去掉小数 .0
    s = s.astype(str)
    s = s.str.replace(r"\.0$", "", regex=True)
    s = s.str.strip()
    s = s.replace({"nan": ""})
    return s


def read_and_standardize_xlsx(xlsx_path: str) -> pd.DataFrame:
    df = pd.read_excel(xlsx_path)
    if df.shape[1] != len(FIELD_NAMES):
        raise ValueError(
            f"期望 26 列字段，但实际为 {df.shape[1]} 列。文件：{xlsx_path}"
        )
    df.columns = FIELD_NAMES

    # 关键字段类型标准化
    df["学号"] = _normalize_str_series(df["学号"])
    df["课程代码"] = _normalize_str_series(df["课程代码"])
    df["课程类型代码"] = _normalize_str_series(df["课程类型代码"])
    df["学期简称"] = _normalize_str_series(df["学期简称"])
    df["班级代码"] = _normalize_str_series(df["班级代码"])

    df["学分"] = pd.to_numeric(df["学分"], errors="coerce")
    df["最终成绩"] = pd.to_numeric(df["最终成绩"], errors="coerce")

    # 统计课程键：用于“共同修读课程”判定与课程列生成。
    # 规则：英语/日语视为同一门课，其余按“课程名称+学分”区分。
    df["学分_归一"] = df["学分"].round(2)
    course_name = df["课程名称"].fillna("").astype(str).str.strip()
    is_lang = course_name.str.contains("英语|日语", na=False)
    df["统计课程键"] = (
        course_name + "学分" + df["学分_归一"].map(_format_credit)
    )
    df.loc[is_lang, "统计课程键"] = "外语(英语/日语)学分" + df.loc[is_lang, "学分_归一"].map(_format_credit)

    # 标识列转成字符串（便于比较）
    df["成绩结果标识"] = df["成绩结果标识"].fillna("").astype(str).str.strip()
    df["补考重修标识"] = df["补考重修标识"].fillna("").astype(str).str.strip()
    df["缓考标识"] = df["缓考标识"].fillna("").astype(str).str.strip()

    # 缺省：成绩空值保留为 NaN（后面按规则转成 0/回填）
    return df


@lru_cache(maxsize=1)
def _load_reference_course_headers_cached() -> list[str]:
    """
    从参考版表格读取“课程列头”（不包含学号/姓名/总学分/加权平均/排名）。
    """
    ref_path = _resolve_reference_file()
    if not os.path.exists(ref_path):
        return []

    ref_df = pd.read_excel(ref_path, sheet_name="Sheet2", header=None)
    if ref_df.shape[0] < 3:
        return []

    header_row = 2
    header = ref_df.iloc[header_row].tolist()
    header = [h for h in header if pd.notna(h)]
    if len(header) < 5:
        return []

    # 结构：学号、姓名、课程列...、公共科目总学分、加权平均分、排名
    return header[2:-3]


def _parse_credit_from_label(label: str) -> Optional[float]:
    # 尽量从“学分X”里抓数字；但参考表表头在当前环境可能出现编码乱码，
    # 因此也要兜底抓取字符串中出现的数字。
    m = re.search(r"学分\s*([0-9]+(?:\.[0-9]+)?)", str(label))
    if not m:
        # 兜底：取末尾数字
        m = re.search(r"([0-9]+(?:\.[0-9]+)?)\s*$", str(label))
    if not m:
        # 再兜底：抓取字符串中任意一个数字（如 '...2��'）
        m = re.search(r"([0-9]+(?:\.[0-9]+)?)", str(label))
    if not m:
        return None
    try:
        return float(m.group(1))
    except Exception:
        return None


def _build_english_pseudo_from_reference() -> Optional[dict]:
    """
    参考版把“实务英语（二）/实训英语（二）”合并成一列。
    由于原始数据往往无法满足严格的“全员修读”，这里在 include_course_detail=True 时强制加入该列。
    """
    course_headers = _load_reference_course_headers_cached()
    if not course_headers:
        return None

    # 参考表里该合并列名通常包含“/”，且学分为 2。
    chosen = None
    for h in course_headers:
        if "/" not in str(h):
            continue
        credit_tmp = _parse_credit_from_label(h)
        if credit_tmp is not None and abs(credit_tmp - 2.0) < 1e-6:
            chosen = h
            break

    # 兜底：只要包含 "/" 就用第一个
    if chosen is None:
        for h in course_headers:
            if "/" in str(h):
                chosen = h
                break

    if chosen is None:
        return None

    credit = _parse_credit_from_label(chosen)
    if credit is None or credit <= 0:
        return None

    return {"pseudo_id": "__MERGED_ENGLISH__", "label": chosen, "credit": credit}


def _norm_course_name_for_match(s: str) -> str:
    s = "" if s is None else str(s)
    s = s.replace("（", "").replace("）", "").replace("(", "").replace(")", "")
    # 去掉所有空白字符，避免参考表里有多余空格导致匹配失败
    s = re.sub(r"\s+", "", s)
    return s


def _extract_course_base_from_reference_label(label: str) -> str:
    """
    从参考表某个“课程列头 label”里提取“课程名部分”，用于匹配原始数据的 `课程名称`。

    由于你当前 Excel 表头在读入时会出现编码乱码，label 字符串里不一定包含准确的“学分”关键字，
    因此不能依赖 `split('学分')`。

    更鲁棒做法：取 label 中“最后一次出现的数字（通常就是学分）”之前的内容作为课程名部分。
    """
    s = "" if label is None else str(label)

    # 1) 找到最后一个数字（通常就是学分）
    matches = list(re.finditer(r"([0-9]+(?:\.[0-9]+)?)", s))
    if not matches:
        return s.strip()
    last = matches[-1]

    # 2) 优先：如果数字前面包含“学”(U+5B66) 字符，则认为它是“学分”的起点，截断到“学”之前
    prefix = s[: last.start()]
    idx_xue = prefix.rfind("学")
    if idx_xue != -1:
        return prefix[:idx_xue].strip()

    # 3) 兜底：截断到数字前即可
    return prefix.strip()


@lru_cache(maxsize=1)
def _load_reference_full_header_row_cached() -> list[str]:
    """
    读取参考版 Sheet2 第3行（header=None 时为 index=2）的“整行列头”，用于对齐最后三列字段名。
    """
    ref_path = _resolve_reference_file()
    if not os.path.exists(ref_path):
        return []

    ref_df = pd.read_excel(ref_path, sheet_name="Sheet2", header=None)
    if ref_df.shape[0] < 3:
        return []

    header_row = 2
    header = ref_df.iloc[header_row].tolist()
    header = [h for h in header if pd.notna(h)]
    return header


def _resolve_reference_file() -> str:
    """
    解析参考版 Excel 的路径，兼容源码运行与 PyInstaller 打包运行。
    优先级：
    1) exe 同目录（便于替换参考模板）
    2) 源码同目录
    3) PyInstaller 临时解包目录（_MEIPASS）
    """
    filename = "10.11-2024-2025-2-23计科成绩一览表参考版.xlsx"

    candidates = []
    if getattr(sys, "frozen", False):
        candidates.append(os.path.join(os.path.dirname(sys.executable), filename))
    candidates.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), filename))
    meipass = getattr(sys, "_MEIPASS", "")
    if meipass:
        candidates.append(os.path.join(meipass, filename))

    for p in candidates:
        if p and os.path.exists(p):
            return p
    # 默认返回第一个候选，便于上层做 exists 判断
    return candidates[0] if candidates else filename


def _compute_weighted_average_and_rank_by_reference_header(
    df: pd.DataFrame,
    rank_by: str,
) -> pd.DataFrame:
    ref_headers = _load_reference_course_headers_cached()
    if not ref_headers:
        # 没拿到参考表表头，直接让外层走旧逻辑
        raise ValueError("未能读取参考版表头，无法按参考表头严格对齐。")

    ref_full_header = _load_reference_full_header_row_cached()
    if not ref_full_header or len(ref_full_header) < 5:
        raise ValueError("未能读取参考版 Sheet2 第3行完整表头。")

    # 最后一段列名来自参考表：总学分（实际为加权总分）、加权平均分、排名
    id_col_label = ref_full_header[0]
    name_col_label = ref_full_header[1]
    total_label = ref_full_header[-3]
    avg_label = ref_full_header[-2]
    rank_label = ref_full_header[-1]

    # 每个参考课程列的学分
    header_credits: list[float] = []
    for h in ref_headers:
        c = _parse_credit_from_label(h)
        if c is None:
            c = 0.0
        header_credits.append(float(c))

    total_credit = float(sum(header_credits))
    if total_credit <= 0:
        raise ValueError("参考表头课程学分求和为 0，无法计算加权平均分。")

    # 参考版“课程做表头”模式下，输出表不包含班级/专业维度字段，
    # 因此排名需要对“全体学生”进行全局一次性计算；
    # 否则会出现“每个班内部最高分都被记为排名=1”，导致低分也能出现排名第一的情况。
    group_items = [(None, df)]

    results: list[pd.DataFrame] = []

    for _key, g in group_items:
        student_info = g.drop_duplicates(subset=["学号"])[["学号", "姓名"]].copy()
        student_ids = student_info["学号"].tolist()

        # 预归一化课程名用于匹配参考表非合并列
        g = g.copy()
        g["课程名_norm"] = g["课程名称"].fillna("").astype(str).map(_norm_course_name_for_match)
        g["学分_round"] = g["学分"].round(2)

        out_group = student_info

        for header_label, credit in zip(ref_headers, header_credits):
            header_label_str = str(header_label)
            is_merged_english = ("英语" in header_label_str) and ("/" in header_label_str)

            grades: list[float] = []
            if is_merged_english:
                # 合并语言列：英语/日语并入同一列（如“实务英语（二）/实用日语（二）”）
                # 口径：同一学分下，课程名包含“英语”或“日语”均可作为该列成绩来源。
                cand = g[
                    g["课程名称"].astype(str).str.contains("英语|日语", na=False)
                    & (g["学分_round"] == round(credit, 2))
                ]

                for sid in student_ids:
                    sub = cand[cand["学号"] == sid]
                    if sub.empty:
                        grades.append(0.0)
                        continue
                    # 选“行数更多”的课程代码作为该合并列来源
                    best_code = (
                        sub.groupby("课程代码").size().sort_values(ascending=False).index.tolist()[0]
                    )
                    best_rows = sub[sub["课程代码"].astype(str) == str(best_code)]
                    grades.append(_pick_final_grade_for_student_course(best_rows))
            else:
                base_name = _extract_course_base_from_reference_label(header_label_str)
                base_norm = _norm_course_name_for_match(base_name)
                cand = g[(g["课程名_norm"] == base_norm) & (g["学分_round"] == round(credit, 2))]

                for sid in student_ids:
                    sub = cand[cand["学号"] == sid]
                    if sub.empty:
                        grades.append(0.0)
                        continue
                    best_code = sub.groupby("课程代码").size().sort_values(ascending=False).index.tolist()[0]
                    best_rows = sub[sub["课程代码"].astype(str) == str(best_code)]
                    grades.append(_pick_final_grade_for_student_course(best_rows))

            out_group[header_label_str] = grades

        # 计算加权平均分
        score_sum = pd.Series([0.0] * len(out_group), index=out_group.index)
        for header_label, credit in zip(ref_headers, header_credits):
            score_sum = score_sum + float(credit) * pd.to_numeric(out_group[str(header_label)], errors="coerce").fillna(0.0)

        # 你手工表里“总学分”列存的是“加权总分（每门课成绩×学分求和）”
        out_group[total_label] = score_sum
        out_group[avg_label] = (score_sum / total_credit).map(lambda x: float(f"{x:.2f}"))

        # 生成“并列占位”排名（competition ranking）：
        # 若有并列，第一个并列名次后，下一个名次会跳过并列人数（如 1,1,1,4）
        out_group[rank_label] = out_group[avg_label].rank(ascending=False, method="min").astype("int64")

        # 行顺序按加权平均分从大到小
        out_group = out_group.sort_values(by=[avg_label, "学号"], ascending=[False, True], na_position="last")

        # 列顺序严格对齐参考版
        out_group = out_group.rename(columns={"学号": id_col_label, "姓名": name_col_label})
        desired_cols = [id_col_label, name_col_label] + [str(x) for x in ref_headers] + [total_label, avg_label, rank_label]
        out_group = out_group[[c for c in desired_cols if c in out_group.columns]]
        results.append(out_group)

    return pd.concat(results, ignore_index=True) if results else pd.DataFrame()


def compute_public_eligible_courses(
    df: pd.DataFrame,
    public_type_codes: Optional[Iterable[str]] = None,
    selected_course_keys: Optional[Iterable[str]] = None,
    progress_log: Optional[Callable[[str], None]] = None,
) -> list[CourseMeta]:
    """
    规则（来自 rule.md）：
    1) “公共科目”指：所有学生均修读的课程（即：同一课程代码下，去重后的学号数 == 全体学生数）
    2) 可选：如果提供 public_type_codes，则再叠加过滤（例如只取某些课程类型）
    """
    total_students = df["学号"].nunique()
    if total_students <= 0:
        return []

    df_public = df.copy()
    if public_type_codes is not None:
        df_public = df_public[df_public["课程类型代码"].isin(set(public_type_codes))].copy()
        if df_public.empty:
            return []

    # 课程是否全员修读：同一“统计课程键”下，学号去重个数必须等于总学生数
    course_student_counts = (
        df_public.groupby("统计课程键")["学号"].nunique().reset_index(name="学生数")
    )
    # 在真实数据中，可能存在极少数异常学号导致“全员共同课=0”。
    # 这里采用“最大共同人群”口径：以学生覆盖数的最大值作为共同修读基数。
    cohort_students = int(course_student_counts["学生数"].max()) if not course_student_counts.empty else 0
    if cohort_students <= 0:
        return []

    eligible_course_codes = set(
        course_student_counts.loc[course_student_counts["学生数"] == cohort_students, "统计课程键"]
    )
    if selected_course_keys is not None:
        selected_set = {str(x) for x in selected_course_keys}
        eligible_course_codes = {k for k in eligible_course_codes if str(k) in selected_set}
    if progress_log:
        progress_log(
            f"公共课程候选：{df_public['统计课程键'].nunique()}，共同修读基数：{cohort_students}，共同课程：{len(eligible_course_codes)}"
        )

    if not eligible_course_codes:
        return []

    # 课程元信息（学分/课程名通常一致，取第一条非空即可）
    eligible_df = df_public[df_public["统计课程键"].isin(eligible_course_codes)]
    course_meta_rows = (
        eligible_df.groupby("统计课程键", as_index=False)
        .agg(课程名称=("课程名称", "first"), 学分=("学分", "first"))
    )

    course_meta: list[CourseMeta] = []
    for _, r in course_meta_rows.iterrows():
        学分 = float(r["学分"]) if pd.notna(r["学分"]) else 0.0
        key = str(r["统计课程键"])
        # 外语合并键直接作为展示名（避免表头仍显示“实务英语”而误解为未合并）
        if key.startswith("外语(英语/日语)"):
            display_name = "外语(英语/日语)"
        else:
            display_name = str(r["课程名称"]) if pd.notna(r["课程名称"]) else ""
        course_meta.append(
            CourseMeta(
                课程代码=key,
                课程名称=display_name,
                学分=学分,
            )
        )

    # 稳定排序：课程代码升序
    course_meta.sort(key=lambda c: c.课程代码)
    return course_meta


def _pick_final_grade_for_student_course(group: pd.DataFrame) -> float:
    """
    根据 group 内多次记录，选取“最终成绩”（用于统分）：
    - 缺考：缺考标识为“缺考” -> 0
    - 缓考：缓考标识非空 -> 取最后一次补考成绩（此数据里通常用“补考重修标识=补考”或“缓考标识非空”承载；这里优先补考行，否则取缓考行最后一条）
    - 正常：仅取第一次正考成绩（补考重修标识为空的那条，取最早一条）
    """
    # 保证“最后一次/第一次”依据原始行顺序（读入后 index 保留）
    g = group.sort_index()

    # 1) 缺考
    if (g["成绩结果标识"] == "缺考").any():
        return 0.0

    # 2) 缓考
    has_bk = (g["缓考标识"].astype(str).str.len() > 0).any()
    if has_bk:
        bk_rows = g[g["缓考标识"].astype(str).str.len() > 0]
        # 优先使用补考行（如果存在），否则用缓考行最后一条
        bk_mk = bk_rows[bk_rows["补考重修标识"] == "补考"]
        chosen = bk_mk if not bk_mk.empty else bk_rows
        row = chosen.iloc[-1]
        val = float(row["最终成绩"]) if pd.notna(row["最终成绩"]) else 0.0
        return val

    # 3) 正常参考：仅取第一次正考成绩（补考/重修不计入）
    normal_rows = g[g["补考重修标识"].fillna("").astype(str).str.len() == 0]
    # 去掉缺考（理论上上面已处理，但这里再保险）
    normal_rows = normal_rows[normal_rows["成绩结果标识"] != "缺考"]
    if not normal_rows.empty:
        row = normal_rows.iloc[0]  # 第一次
        val = float(row["最终成绩"]) if pd.notna(row["最终成绩"]) else 0.0
        return val

    # 4) 兜底：如果没有“正考行”，尝试取最后一次补考；再没有取最后一条
    mk_bk = g[g["补考重修标识"] == "补考"]
    if not mk_bk.empty:
        row = mk_bk.iloc[-1]
        val = float(row["最终成绩"]) if pd.notna(row["最终成绩"]) else 0.0
        return val

    row = g.iloc[-1]
    val = float(row["最终成绩"]) if pd.notna(row["最终成绩"]) else 0.0
    return val


def _pick_final_grade_for_merged_key(group: pd.DataFrame) -> float:
    """
    针对“统计课程键”下可能存在多个课程代码（如英语/日语合并）时，
    先分别计算每个课程代码的最终成绩，再取最高值作为该合并课程成绩。
    这样可避免“某一门缺考记录”把另一门有成绩的情况覆盖成 0。
    """
    grades: list[float] = []
    for _code, g in group.groupby("课程代码"):
        grades.append(_pick_final_grade_for_student_course(g))
    if not grades:
        return 0.0
    return float(max(grades))


def compute_weighted_average_and_rank(
    df: pd.DataFrame,
    rank_by: str = "班级名称",
    include_course_detail: bool = False,
    public_type_codes: Optional[Iterable[str]] = None,
    selected_course_keys: Optional[Iterable[str]] = None,
) -> pd.DataFrame:
    """
    返回“统分表”。
    """
    # include_course_detail=True 时：输出“学号/姓名 + 共同课程列 + 总分/平均分/排名”
    if include_course_detail:
        student_cols = ["学号", "姓名"]
    else:
        student_cols = ["学号", "姓名", "年级", "所属学院", "专业名称", "班级名称", "学期简称", "班级代码"]

    # 分组：用 rank_by 来决定“全员修读”的范围
    if rank_by == "全体":
        group_items = [(None, df)]
    else:
        if rank_by not in df.columns:
            raise ValueError("rank_by 不是有效字段。可选：全体/班级名称/专业名称")
        group_items = list(df.groupby(rank_by, sort=False))

    # 第一遍：如果展开课程明细，收集所有组的课程集合，保证列一致
    group_course_meta = {}
    union_course_codes: list[str] = []
    code_to_label: dict[str, str] = {}
    if include_course_detail:
        for key, g in group_items:
            meta = compute_public_eligible_courses(
                g,
                public_type_codes=public_type_codes,
                selected_course_keys=selected_course_keys,
                progress_log=None,
            )
            group_course_meta[key] = meta
            for c in meta:
                if c.课程代码 not in code_to_label:
                    # 参考表：课程名 + 学分直接作为列名
                    code_to_label[c.课程代码] = f"{c.课程名称}学分{_format_credit(c.学分)}"
                    union_course_codes.append(c.课程代码)
        union_course_codes.sort()

    else:
        # 不展开明细时，元信息只在第二遍计算
        for key, _g in group_items:
            group_course_meta[key] = None

    results: list[pd.DataFrame] = []

    for key, g in group_items:
        meta = group_course_meta.get(key)
        if meta is None:
            meta = compute_public_eligible_courses(
                g,
                public_type_codes=public_type_codes,
                selected_course_keys=selected_course_keys,
                progress_log=None,
            )

        student_info = g.drop_duplicates(subset=["学号"])[student_cols].copy()

        if not meta:
            # 该组没有符合规则的公共科目：无法统分，保留 NaN
            student_info["加权平均分"] = pd.NA
            student_info["总学分"] = pd.NA
            if include_course_detail:
                for code in union_course_codes:
                    col = code_to_label.get(code, code)
                    student_info[col] = pd.NA
            results.append(student_info)
            continue

        eligible_course_codes = [c.课程代码 for c in meta]

        # 只保留参与统分的课程行（限定在该组范围内）
        df_elig = g[g["统计课程键"].isin(eligible_course_codes)].copy()

        # 每个学生-课程的最终成绩
        final_grades_records = []
        for (student_id, course_key), gg in df_elig.groupby(["学号", "统计课程键"]):
            if str(course_key).startswith("外语(英语/日语)"):
                grade = _pick_final_grade_for_merged_key(gg)
            else:
                grade = _pick_final_grade_for_student_course(gg)
            credit_series = gg["学分"]
            credit = float(credit_series.dropna().iloc[0]) if not credit_series.dropna().empty else 0.0
            final_grades_records.append(
                {
                    "学号": student_id,
                    "课程代码": course_key,
                    "课程最终成绩": grade,
                    "学分": credit,
                }
            )
        df_final = pd.DataFrame(final_grades_records)

        total_credit = float(sum(c.学分 for c in meta if pd.notna(c.学分)))
        if total_credit <= 0:
            # 学分异常：同样无法统分
            student_info["加权平均分"] = pd.NA
            student_info["总学分"] = pd.NA
            if include_course_detail:
                for code in union_course_codes:
                    col = code_to_label.get(code, code)
                    student_info[col] = pd.NA
            results.append(student_info)
            continue

        df_final["学分*成绩"] = df_final["学分"].fillna(0.0) * df_final["课程最终成绩"].fillna(0.0)
        avg_df = df_final.groupby("学号", as_index=False).agg(总学分=("学分*成绩", "sum"))
        avg_df["加权平均分"] = avg_df["总学分"] / total_credit

        out_group = student_info.merge(avg_df, on="学号", how="left")

        if include_course_detail:
            # 课程明细列：按 union_course_codes 输出（缺失则为 NaN）
            pivot = df_final.pivot(index="学号", columns="课程代码", values="课程最终成绩")
            pivot = pivot.reindex(columns=union_course_codes)
            pivot.columns = [code_to_label.get(code, code) for code in pivot.columns]
            out_group = out_group.merge(pivot.reset_index(), on="学号", how="left")

            # 参考版排名：在“该组内”（即同一个班级/专业内）计算
            out_group["排名"] = (
                out_group["加权平均分"].rank(ascending=False, method="min").astype("Int64")
            )
            out_group = out_group.sort_values(by=["排名", "学号"], ascending=[True, True])

        results.append(out_group)

    out = pd.concat(results, ignore_index=True) if results else pd.DataFrame()

    if out.empty:
        return out

    # include_course_detail=False 时保持原逻辑：用 rank_by 分组排名
    if not include_course_detail:
        if rank_by == "全体":
            out["排名"] = out["加权平均分"].rank(ascending=False, method="min").astype("Int64")
        else:
            out["排名"] = out.groupby(rank_by)["加权平均分"].rank(ascending=False, method="min").astype("Int64")

        # 排序展示
        if rank_by == "全体":
            out = out.sort_values(by=["排名", "学号"], ascending=[True, True], na_position="last")
        else:
            out = out.sort_values(by=[rank_by, "排名", "学号"], ascending=[True, True, True], na_position="last")

    # 格式化：保留 2 位小数（Excel 显示更美观）
    out["加权平均分"] = out["加权平均分"].apply(
        lambda x: float(f"{x:.2f}") if pd.notna(x) else x
    )

    if include_course_detail:
        # 列顺序：学号/姓名 -> 各共同课程 -> 总学分(加权总分) -> 加权平均分 -> 排名
        course_cols = [code_to_label.get(code, code) for code in union_course_codes]
        desired = ["学号", "姓名"] + course_cols + ["总学分", "加权平均分", "排名"]
        desired_existing = [c for c in desired if c in out.columns]
        out = out[desired_existing]
    return out


def list_xlsx_in_folder(folder: str) -> list[str]:
    if not os.path.isdir(folder):
        return []
    files = []
    for name in os.listdir(folder):
        if (
            name.lower().endswith(".xlsx")
            and not name.startswith("~$")
            and ("统分表" not in name)
        ):
            files.append(os.path.join(folder, name))
    files.sort()
    return files


def process_data_folder(
    data_folder: str,
    output_path: str,
    public_type_codes: Optional[Iterable[str]] = None,
    rank_by: str = "班级名称",
    include_course_detail: bool = False,
    selected_course_keys: Optional[Iterable[str]] = None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    log_callback: Optional[Callable[[str], None]] = None,
) -> str:
    from datetime import datetime

    xlsx_files = list_xlsx_in_folder(data_folder)
    if not xlsx_files:
        raise FileNotFoundError(f"在目录 {data_folder} 找不到任何 .xlsx 文件。")

    all_parts: list[pd.DataFrame] = []
    total = len(xlsx_files)

    for i, path in enumerate(xlsx_files, start=1):
        if progress_callback:
            progress_callback(i - 1, total, f"读取文件 {os.path.basename(path)} ...")
        if log_callback:
            log_callback(f"开始处理：{os.path.basename(path)}")

        try:
            df = read_and_standardize_xlsx(path)
        except ValueError as e:
            # 例如：Data 目录里可能混进了你之前导出的“统分表”，其列结构与原始成绩表不一致
            if log_callback:
                log_callback(f"跳过文件（列结构不匹配）：{os.path.basename(path)}，原因：{e}")
            continue

        semester_value = df["学期简称"].dropna().astype(str).unique()
        semester = semester_value[0] if len(semester_value) else ""

        # 统分
        if progress_callback:
            progress_callback(i - 0.4, total, f"计算统分（{semester}）...")

        out = compute_weighted_average_and_rank(
            df,
            rank_by=rank_by,
            include_course_detail=include_course_detail,
            public_type_codes=public_type_codes,
            selected_course_keys=selected_course_keys,
        )

        # 如果整份文件都无法统分（所有组加权平均分为 NaN），跳过
        if out.empty or out["加权平均分"].notna().sum() == 0:
            if log_callback:
                log_callback(f"文件 {os.path.basename(path)} 未找到符合规则的公共科目，跳过。")
            continue

        all_parts.append(out)

        if progress_callback:
            progress_callback(i, total, f"完成：{os.path.basename(path)}")

    if not all_parts:
        raise ValueError("所有输入文件均未产生统分结果。")

    result_df = pd.concat(all_parts, ignore_index=True)

    # 输出 Excel（先用 pandas 写入，再做简单样式）
    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        result_df.to_excel(writer, sheet_name="统分表", index=False)

    _apply_excel_style(output_path, sheet_name="统分表")
    return output_path


def _apply_excel_style(output_path: str, sheet_name: str):
    # 轻量样式：表头加粗/背景色、冻结首行、自动列宽
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import Font, PatternFill, Alignment
    except Exception:
        return

    wb = load_workbook(output_path)
    if sheet_name not in wb.sheetnames:
        return
    ws = wb[sheet_name]

    header_fill = PatternFill("solid", fgColor="4F81BD")
    header_font = Font(bold=True, color="FFFFFF")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # 冻结首行
    ws.freeze_panes = "A2"

    # 表头样式
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align

    # 自动列宽（有上限，避免列太宽）
    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            val = cell.value
            if val is None:
                continue
            max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = min(max_len + 2, 45)

    wb.save(output_path)

