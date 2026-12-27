# -*- coding: utf-8 -*-
"""
Apple 健康导出「整包拆解」脚本
================================
读取  05-原始导出/导出.xml（Apple Health 官方导出），输出：
  00-数据总览.csv / 00-说明.md
  01-每日健康汇总.csv
  02-每日指标/  （9 个每日派生表）
  03-分类明细/  （19 种 Record 类型逐条 CSV + 心率去重明细）
  04-运动与身体/（体能训练、活动摘要、身体测量、体能指标）

只使用 Python 标准库；CSV 为 UTF-8 带 BOM（Excel 可直接打开）。
重新导出健康数据后：用新的导出包替换 05-原始导出 里的文件，再运行本脚本即可。
"""
import os
import re
import sys
import csv
import math
from datetime import datetime, timedelta, date, time
from collections import defaultdict, Counter
import xml.etree.ElementTree as ET

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

BASE = os.path.dirname(os.path.abspath(__file__))
# 主来源设备名：即 Apple 健康导出里 sourceName / device 字段出现的名字。
# 默认 iPhone，可用环境变量覆盖以适配自己的设备名。
PRIMARY_SOURCE = os.environ.get("HEALTH_PRIMARY_SOURCE", "iPhone")
SECONDARY_SOURCE = os.environ.get("HEALTH_SECONDARY_SOURCE", SECONDARY_SOURCE)
XML_PATH = os.path.join(BASE, "05-原始导出", "导出.xml")
DIR_DAILY = os.path.join(BASE, "02-每日指标")
DIR_DETAIL = os.path.join(BASE, "03-分类明细")
DIR_MOTION = os.path.join(BASE, "04-运动与身体")
for _d in (DIR_DAILY, DIR_DETAIL, DIR_MOTION):
    os.makedirs(_d, exist_ok=True)

# ------------------------------------------------------------------
# 类型定义：Apple HealthKit 类型 -> (文件名, 中文名, 换算倍率, 说明)
# ------------------------------------------------------------------
TYPE_META = {
    "HKQuantityTypeIdentifierStepCount":                    ("步数", "步数", 1, ""),
    "HKQuantityTypeIdentifierBasalEnergyBurned":            ("静息能量", "静息能量", 1, "iPhone 估算的基础代谢能量"),
    "HKQuantityTypeIdentifierHeartRate":                    ("心率", "心率", 1, "来源为小米运动健康；原始表含重复同步记录，另有去重表"),
    "HKQuantityTypeIdentifierWalkingSpeed":                 ("步行速度", "步行速度", 1, ""),
    "HKQuantityTypeIdentifierWalkingStepLength":            ("步长", "步长", 1, ""),
    "HKQuantityTypeIdentifierWalkingDoubleSupportPercentage": ("步行双支撑百分比", "步行双支撑占比", 100, "Apple 原始值为 0–1，已换算为 %"),
    "HKQuantityTypeIdentifierActiveEnergyBurned":           ("活动能量", "活动能量", 1, "多来源：iPhone / Keep / 训记 / 小米运动健康"),
    "HKQuantityTypeIdentifierDistanceWalkingRunning":       ("步行跑步距离", "步行+跑步距离", 1, ""),
    "HKQuantityTypeIdentifierWalkingAsymmetryPercentage":   ("步行不对称百分比", "步行不对称占比", 100, "Apple 原始值为 0–1，已换算为 %"),
    "HKQuantityTypeIdentifierHeadphoneAudioExposure":       ("耳机音频暴露", "耳机音频暴露", 1, "iPhone 播放媒体音频时的估算声压级（dBASPL）"),
    "HKQuantityTypeIdentifierFlightsClimbed":               ("爬楼层数", "爬楼层数", 1, ""),
    "HKCategoryTypeIdentifierSleepAnalysis":                ("睡眠分析", "睡眠分析", 1, "分类记录：卧床 / 核心 / 深睡 / REM / 未分期 / 清醒"),
    "HKQuantityTypeIdentifierAppleWalkingSteadiness":       ("步行稳定性", "步行稳定性", 100, "Apple 原始值为 0–1，已换算为 %"),
    "HKQuantityTypeIdentifierVO2Max":                       ("最大摄氧量", "最大摄氧量", 1, "来源：小米运动健康"),
    "HKQuantityTypeIdentifierBodyMass":                     ("体重", "体重", 1, ""),
    "HKQuantityTypeIdentifierBodyMassIndex":                ("BMI", "BMI", 1, ""),
    "HKQuantityTypeIdentifierHeight":                       ("身高", "身高", 1, ""),
    "HKQuantityTypeIdentifierBodyFatPercentage":            ("体脂率", "体脂率", 100, "Apple 原始值为 0–1，已换算为 %"),
    "HKDataTypeSleepDurationGoal":                          ("睡眠时长目标", "睡眠时长目标", 1, ""),
}

SLEEP_STAGE = {
    "HKCategoryValueSleepAnalysisInBed": "卧床",
    "HKCategoryValueSleepAnalysisAsleep": "睡眠(未分期)",
    "HKCategoryValueSleepAnalysisAsleepUnspecified": "睡眠(未分期)",
    "HKCategoryValueSleepAnalysisAsleepCore": "核心睡眠",
    "HKCategoryValueSleepAnalysisAsleepDeep": "深睡",
    "HKCategoryValueSleepAnalysisAsleepREM": "REM",
    "HKCategoryValueSleepAnalysisAwake": "清醒",
}
ASLEEP_STAGES = ("核心睡眠", "深睡", "REM", "睡眠(未分期)")

WORKOUT_CN = {
    "HKWorkoutActivityTypeWalking": "步行",
    "HKWorkoutActivityTypeRunning": "跑步",
    "HKWorkoutActivityTypeTraditionalStrengthTraining": "传统力量训练",
    "HKWorkoutActivityTypeStairs": "爬楼",
    "HKWorkoutActivityTypeRowing": "划船",
    "HKWorkoutActivityTypeCycling": "骑行",
    "HKWorkoutActivityTypeSwimming": "游泳",
}

def parse_dt(s):
    return datetime.strptime(s, "%Y-%m-%d %H:%M:%S %z")

def fmt_dt(dt):
    return dt.strftime("%Y-%m-%d %H:%M:%S")

def device_name(dev_str):
    if not dev_str:
        return ""
    m = re.search(r"name:([^,]+)", dev_str)
    return m.group(1).strip() if m else ""

def r2(x):
    try:
        return round(float(x), 2)
    except (TypeError, ValueError):
        return ""

def fmt_val(v, nd=4):
    """去掉无意义的尾随 0，但保留原始精度"""
    s = f"{float(v):.{nd}f}".rstrip("0").rstrip(".")
    return s if s not in ("", "-0") else "0"

def write_csv(path, header, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)

# ------------------------------------------------------------------
# 打开「分类明细」文件
# ------------------------------------------------------------------
detail_fhs = {}
def get_detail_writer(hk_type):
    if hk_type in detail_fhs:
        return detail_fhs[hk_type]
    slug, cn, _, _ = TYPE_META[hk_type]
    fh = open(os.path.join(DIR_DETAIL, f"{slug}_明细.csv"), "w", newline="", encoding="utf-8-sig")
    w = csv.writer(fh)
    if hk_type == "HKCategoryTypeIdentifierSleepAnalysis":
        w.writerow(["开始时间", "结束时间", "时长_分钟", "睡眠阶段", "原始值", "来源", "设备"])
    else:
        w.writerow(["开始时间", "结束时间", "时长_分钟", "数值", "单位", "来源", "设备"])
    detail_fhs[hk_type] = (fh, w)
    return detail_fhs[hk_type]

# 心率去重表
hr_dedup_fh = open(os.path.join(DIR_DETAIL, "心率_去重明细.csv"), "w", newline="", encoding="utf-8-sig")
hr_dedup_w = csv.writer(hr_dedup_fh)
hr_dedup_w.writerow(["时间(整点区间)", "结束时间", "心率_bpm", "来源", "设备"])

# ------------------------------------------------------------------
# 流式解析
# ------------------------------------------------------------------
stats = {}   # type -> dict(count, min, max, units, sources)
def touch_stat(t, sd, ed, unit, source):
    s = stats.get(t)
    if s is None:
        s = stats[t] = dict(count=0, min=sd, max=ed, units=Counter(), sources=Counter())
    s["count"] += 1
    if sd < s["min"]: s["min"] = sd
    if ed > s["max"]: s["max"] = ed
    s["units"][unit] += 1
    s["sources"][source] += 1

steps_daily = defaultdict(lambda: defaultdict(float))   # date -> source -> steps
steps_cnt = defaultdict(lambda: defaultdict(int))
energy_daily = defaultdict(lambda: defaultdict(float))  # date -> source -> kcal
energy_cnt = defaultdict(lambda: defaultdict(int))
basal_daily = defaultdict(float); basal_cnt = defaultdict(int)
dist_daily = defaultdict(lambda: defaultdict(float)); dist_cnt = defaultdict(lambda: defaultdict(int))
flights_daily = defaultdict(float); flights_cnt = defaultdict(int)
walk_sum = defaultdict(lambda: defaultdict(float))       # date -> metric -> sum
walk_cnt = defaultdict(lambda: defaultdict(int))
hr_raw_cnt = defaultdict(int)
hr_vals = defaultdict(list)
hr_seen = set()
hp_day = defaultdict(float)
hp_day_dev = defaultdict(lambda: defaultdict(float))
hp_day_cnt = defaultdict(int)
sleep_rows = []
body_rows = []
fitness_rows = []
workout_rows = []
activity_rows = []
earliest = None
latest = None

hp_re = re.compile(r"^(\d{4}-\d{2}-\d{2}) (\d{2}):(\d{2}):(\d{2})")

# 用 iterparse
ctx = ET.iterparse(XML_PATH, events=("end",))
for _, el in ctx:
    tag = el.tag

    if tag == "Record":
        a = el.attrib
        t = a.get("type", "")
        source = a.get("sourceName", "")
        sd_s = a.get("startDate", "")
        ed_s = a.get("endDate", "")
        sd = parse_dt(sd_s); ed = parse_dt(ed_s)
        day = sd.strftime("%Y-%m-%d")
        if earliest is None or day < earliest: earliest = day
        if latest is None or day > latest: latest = day
        unit = a.get("unit", "")
        val_raw = a.get("value", "")
        dev = device_name(a.get("device", ""))
        dur_min = (ed - sd).total_seconds() / 60.0
        touch_stat(t, day, ed.strftime("%Y-%m-%d"), unit, source)

        if t not in TYPE_META:
            # 未来新增类型：单独写入其它记录
            fh, w = get_detail_writer(t)
            w.writerow([fmt_dt(sd), fmt_dt(ed), round(dur_min, 2), val_raw, unit, source, dev])
            el.clear(); continue

        slug, cn, scale, note = TYPE_META[t]

        # ---- 写入分类明细 ----
        fh, w = get_detail_writer(t)
        if t == "HKCategoryTypeIdentifierSleepAnalysis":
            stage = SLEEP_STAGE.get(val_raw, val_raw)
            w.writerow([fmt_dt(sd), fmt_dt(ed), round(dur_min, 2), stage, val_raw, source, dev])
            sleep_rows.append(dict(start=sd, end=ed, dur=dur_min, stage=stage, source=source))
        else:
            try:
                v = float(val_raw)
            except (TypeError, ValueError):
                v = None
            v_out = v * scale if (v is not None) else ""
            unit_out = "%" if scale == 100 else unit
            if t == "HKQuantityTypeIdentifierBodyMassIndex":
                unit_out = "kg/m²"
            w.writerow([fmt_dt(sd), fmt_dt(ed), round(dur_min, 2),
                        fmt_val(v_out) if v is not None else val_raw, unit_out, source, dev])

            # ---- 每日聚合 ----
            if v is not None:
                if t == "HKQuantityTypeIdentifierStepCount":
                    steps_daily[day][source] += v; steps_cnt[day][source] += 1
                elif t == "HKQuantityTypeIdentifierActiveEnergyBurned":
                    energy_daily[day][source] += v; energy_cnt[day][source] += 1
                elif t == "HKQuantityTypeIdentifierBasalEnergyBurned":
                    basal_daily[day] += v; basal_cnt[day] += 1
                elif t == "HKQuantityTypeIdentifierDistanceWalkingRunning":
                    dist_daily[day][source] += v; dist_cnt[day][source] += 1
                elif t == "HKQuantityTypeIdentifierFlightsClimbed":
                    flights_daily[day] += v; flights_cnt[day] += 1
                elif t == "HKQuantityTypeIdentifierWalkingSpeed":
                    if dur_min > 0: walk_sum[day]["speed"] += v; walk_cnt[day]["speed"] += 1
                elif t == "HKQuantityTypeIdentifierWalkingStepLength":
                    if dur_min > 0: walk_sum[day]["step_len"] += v; walk_cnt[day]["step_len"] += 1
                elif t == "HKQuantityTypeIdentifierWalkingDoubleSupportPercentage":
                    if dur_min > 0: walk_sum[day]["double_support"] += v * 100; walk_cnt[day]["double_support"] += 1
                elif t == "HKQuantityTypeIdentifierWalkingAsymmetryPercentage":
                    if dur_min > 0: walk_sum[day]["asymmetry"] += v * 100; walk_cnt[day]["asymmetry"] += 1
                elif t == "HKQuantityTypeIdentifierHeartRate":
                    hr_raw_cnt[day] += 1
                    key = (sd_s, ed_s, val_raw)
                    if key not in hr_seen:
                        hr_seen.add(key)
                        hr_vals[day].append(v)
                        hr_dedup_w.writerow([fmt_dt(sd), fmt_dt(ed), fmt_val(v), source, dev])
                elif t == "HKQuantityTypeIdentifierHeadphoneAudioExposure":
                    if ed > sd:
                        cur = sd
                        while cur < ed:
                            nxt = datetime.combine(cur.date() + timedelta(days=1), time.min, tzinfo=cur.tzinfo)
                            seg_end = min(ed, nxt)
                            sec = (seg_end - cur).total_seconds()
                            d2 = cur.strftime("%Y-%m-%d")
                            hp_day[d2] += sec
                            hp_day_dev[d2][dev or "未知设备"] += sec
                            hp_day_cnt[d2] += 1
                            cur = seg_end
                elif t in ("HKQuantityTypeIdentifierBodyMass", "HKQuantityTypeIdentifierBodyMassIndex",
                           "HKQuantityTypeIdentifierHeight", "HKQuantityTypeIdentifierBodyFatPercentage"):
                    body_rows.append(dict(dt=sd, metric=cn, value=v_out, unit=unit_out, source=source))
                elif t in ("HKQuantityTypeIdentifierVO2Max", "HKQuantityTypeIdentifierAppleWalkingSteadiness"):
                    fitness_rows.append(dict(dt=sd, metric=cn, value=v_out, unit=unit_out, source=source))
        el.clear()

    elif tag == "Workout":
        a = el.attrib
        src = a.get("sourceName", "")
        sd = parse_dt(a["startDate"]); ed = parse_dt(a["endDate"])
        dur = float(a.get("duration", 0) or 0)
        # durationUnit 全部为 min（若遇到其他单位简单换算）
        du = a.get("durationUnit", "min")
        if du == "sec": dur = dur / 60.0
        elif du == "hr": dur = dur * 60.0
        active = ""; distance = ""; basal = ""
        meta = {}
        for c in el:
            if c.tag == "WorkoutStatistics":
                st = c.attrib.get("type", "")
                sv = c.attrib.get("sum", "")
                if st == "HKQuantityTypeIdentifierActiveEnergyBurned": active = sv
                elif st == "HKQuantityTypeIdentifierDistanceWalkingRunning": distance = sv
                elif st == "HKQuantityTypeIdentifierBasalEnergyBurned": basal = sv
            elif c.tag == "MetadataEntry":
                meta[c.attrib.get("key", "")] = c.attrib.get("value", "")
        brand = meta.get("HKWorkoutBrandName", "")
        extra = []
        for k in ("完成个数", "持续时间", "HKIndoorWorkout"):
            if k in meta: extra.append(f"{k}={meta[k]}")
        workout_rows.append(dict(
            day=sd.strftime("%Y-%m-%d"), start=fmt_dt(sd), end=fmt_dt(ed), dur=round(dur, 2),
            type=WORKOUT_CN.get(a.get("workoutActivityType", ""), a.get("workoutActivityType", "")),
            active=float(active) if active else "", distance=float(distance) if distance else "",
            basal=float(basal) if basal else "", source=src, brand=brand, extra="; ".join(extra),
        ))
        if earliest is None or sd.strftime("%Y-%m-%d") < earliest: earliest = sd.strftime("%Y-%m-%d")
        if latest is None or ed.strftime("%Y-%m-%d") > latest: latest = ed.strftime("%Y-%m-%d")
        el.clear()

    elif tag == "ActivitySummary":
        a = el.attrib
        d = a.get("dateComponents", "")
        try:
            activity_rows.append(dict(
                date=d,
                active=float(a.get("activeEnergyBurned", "")),
                active_goal=float(a.get("activeEnergyBurnedGoal", "")),
                move_min=float(a.get("appleMoveTime", "")),
                move_goal=float(a.get("appleMoveTimeGoal", "")),
                exercise=float(a.get("appleExerciseTime", "")),
                exercise_goal=float(a.get("appleExerciseTimeGoal", "")),
                stand=float(a.get("appleStandHours", "")),
                stand_goal=float(a.get("appleStandHoursGoal", "")),
            ))
        except (TypeError, ValueError):
            pass
        el.clear()

    elif tag == "ExportDate":
        EXPORT_DATE = el.attrib.get("value", "")
        el.clear()

# 补上未来可能出现的类型文件
for t in stats:
    if t not in TYPE_META:
        get_detail_writer(t)
for fh, _ in detail_fhs.values():
    fh.close()
hr_dedup_fh.close()

# ------------------------------------------------------------------
# 日期范围
# ------------------------------------------------------------------
DAY0 = date.fromisoformat(earliest)
DAY1 = date.fromisoformat(latest)
ALL_DAYS = []
d = DAY0
while d <= DAY1:
    ALL_DAYS.append(d.isoformat())
    d += timedelta(days=1)

# 睡眠聚合（按醒来日期 = endDate 的日期）
sleep_daily = defaultdict(lambda: defaultdict(float))  # (date, source) -> stage minutes
sleep_cnt = defaultdict(int)
sleep_stage_min = defaultdict(float)  # date -> asleep stage sum (all sources)
for r in sleep_rows:
    wake = r["end"].strftime("%Y-%m-%d")
    key = (wake, r["source"])
    sleep_daily[key][r["stage"]] += r["dur"]
    sleep_cnt[key] += 1
    if r["stage"] in ASLEEP_STAGES:
        sleep_stage_min[wake] += r["dur"]

# 心率每日统计
hr_daily = {}
for day, vals in hr_vals.items():
    if vals:
        hr_daily[day] = dict(mn=min(vals), avg=sum(vals) / len(vals), mx=max(vals),
                             n=len(vals), raw=hr_raw_cnt.get(day, len(vals)))

# 耳机主设备
def main_hp_dev(day):
    dd = hp_day_dev.get(day)
    if not dd: return ""
    return max(dd.items(), key=lambda kv: kv[1])[0]

# ------------------------------------------------------------------
# 00-数据总览.csv
# ------------------------------------------------------------------
overview = []
order_pref = list(TYPE_META.keys())
for t in order_pref:
    if t not in stats: continue
    s = stats[t]
    slug, cn, _, note = TYPE_META[t]
    units = "/".join(s["units"].keys())
    src_txt = "；".join(f"{k} {v}" for k, v in s["sources"].most_common())
    overview.append([t, cn, s["count"], units, s["min"], s["max"], src_txt, note])
for t in stats:
    if t not in TYPE_META:
        s = stats[t]
        overview.append([t, t, s["count"], "/".join(s["units"].keys()), s["min"], s["max"], "；".join(f"{k} {v}" for k, v in s["sources"].most_common()), ""])
overview.append(["HKWorkout", "体能训练", len(workout_rows), "", min((w["day"] for w in workout_rows), default=""), max((w["day"] for w in workout_rows), default=""), "；".join(f"{k} {v}" for k, v in Counter(w["source"] for w in workout_rows).most_common()), "含活动能量、距离等统计"])
overview.append(["HKActivitySummary", "活动摘要", len(activity_rows), "", min((a["date"] for a in activity_rows), default=""), max((a["date"] for a in activity_rows), default=""), "Apple 健身记录", "活动圆环每日摘要"])
write_csv(os.path.join(BASE, "00-数据总览.csv"),
          ["类型", "中文名", "记录数", "单位", "最早开始", "最晚结束", "来源分布", "说明"], overview)

# ------------------------------------------------------------------
# 01-每日健康汇总.csv
# ------------------------------------------------------------------
summary_rows = []
for day in ALL_DAYS:
    # 步数
    steps = steps_daily.get(day, {}).get(PRIMARY_SOURCE)
    steps_out = int(round(steps)) if steps is not None else ""
    # 活动能量
    ae = energy_daily.get(day, {}).get(PRIMARY_SOURCE)
    ae_out = r2(ae) if ae is not None else ""
    # 静息能量
    be = basal_daily.get(day)
    be_out = r2(be) if be is not None else ""
    # 距离
    de = dist_daily.get(day, {}).get(PRIMARY_SOURCE)
    de_out = r2(de) if de is not None else ""
    # 爬楼
    fl = flights_daily.get(day)
    fl_out = int(round(fl)) if fl is not None else ""
    # 步行指标
    def wavg(k):
        c = walk_cnt.get(day, {}).get(k, 0)
        return round(walk_sum[day][k] / c, 2) if c else ""
    hr = hr_daily.get(day)
    sl = sleep_stage_min.get(day)
    hp = hp_day.get(day)
    summary_rows.append([
        day, steps_out, ae_out, be_out, de_out, fl_out,
        wavg("speed"), wavg("step_len"), wavg("double_support"), wavg("asymmetry"),
        r2(hr["mn"]) if hr else "", r2(hr["avg"]) if hr else "", r2(hr["mx"]) if hr else "",
        round(sl / 60.0, 2) if sl else "",
        round(hp / 3600.0, 2) if hp else 0,
    ])
write_csv(os.path.join(BASE, "01-每日健康汇总.csv"),
          ["日期", "步数", "活动能量_kcal", "静息能量_kcal", "步行跑步距离_km", "爬楼层数",
           "步行速度_kmh", "步长_cm", "步行双支撑_%", "步行不对称_%",
           "心率_最低", "心率_平均", "心率_最高", "睡眠_小时", "耳机时长_小时"], summary_rows)

# ------------------------------------------------------------------
# 02-每日指标
# ------------------------------------------------------------------
# 步数每日
rows = []
for day in ALL_DAYS:
    ip = steps_daily.get(day, {}).get(PRIMARY_SOURCE)
    mi = steps_daily.get(day, {}).get(SECONDARY_SOURCE)
    rows.append([day, int(round(ip)) if ip is not None else "", int(round(mi)) if mi is not None else "",
                 steps_cnt.get(day, {}).get(PRIMARY_SOURCE, 0), steps_cnt.get(day, {}).get(SECONDARY_SOURCE, 0)])
write_csv(os.path.join(DIR_DAILY, "步数_每日.csv"),
          ["日期", "步数_iPhone", "步数_小米运动健康", "记录数_iPhone", "记录数_小米运动健康"], rows)

# 活动能量每日
energy_sources = [PRIMARY_SOURCE, "Keep", "训记", SECONDARY_SOURCE]
rows = []
for day in ALL_DAYS:
    if day not in energy_daily: continue
    src = energy_daily[day]
    rows.append([day] + [r2(src.get(s, 0)) if src.get(s) is not None else 0 for s in [PRIMARY_SOURCE, "Keep", "训记", SECONDARY_SOURCE]] + [sum(energy_cnt[day].values())])
write_csv(os.path.join(DIR_DAILY, "活动能量_每日.csv"),
          ["日期", "iPhone_kcal", "Keep_kcal", "训记_kcal", "小米运动健康_kcal", "记录数"], rows)

# 距离每日
dist_sources = sorted({s for dd in dist_daily.values() for s in dd})
rows = []
for day in ALL_DAYS:
    if day not in dist_daily: continue
    rows.append([day] + [r2(dist_daily[day].get(s, 0)) for s in dist_sources] + [r2(sum(dist_daily[day].values()))])
write_csv(os.path.join(DIR_DAILY, "步行跑步距离_每日.csv"),
          ["日期"] + [f"{s}_km" for s in dist_sources] + ["合计_km"], rows)

# 静息能量每日
rows = [[day, r2(basal_daily[day]), basal_cnt[day]] for day in ALL_DAYS if day in basal_daily]
write_csv(os.path.join(DIR_DAILY, "静息能量_每日.csv"), ["日期", "静息能量_kcal", "记录数"], rows)

# 爬楼层数每日
rows = [[day, int(round(flights_daily[day])), flights_cnt[day]] for day in ALL_DAYS if day in flights_daily]
write_csv(os.path.join(DIR_DAILY, "爬楼层数_每日.csv"), ["日期", "爬楼层数", "记录数"], rows)

# 心率每日
rows = []
for day in ALL_DAYS:
    h = hr_daily.get(day)
    if not h: continue
    rows.append([day, r2(h["mn"]), r2(h["avg"]), r2(h["mx"]), h["n"], h["raw"]])
write_csv(os.path.join(DIR_DAILY, "心率_每日.csv"),
          ["日期", "最低_bpm", "平均_bpm", "最高_bpm", "去重条数", "原始条数"], rows)

# 睡眠每日
rows = []
for (day, source), stages in sorted(sleep_daily.items()):
    asleep = sum(stages.get(s, 0) for s in ASLEEP_STAGES)
    rows.append([day, source, sleep_cnt[(day, source)],
                 round(stages.get("卧床", 0), 1), round(asleep, 1),
                 round(stages.get("核心睡眠", 0), 1), round(stages.get("深睡", 0), 1),
                 round(stages.get("REM", 0), 1), round(stages.get("睡眠(未分期)", 0), 1),
                 round(stages.get("清醒", 0), 1)])
write_csv(os.path.join(DIR_DAILY, "睡眠_每日.csv"),
          ["醒来日期", "来源", "记录数", "卧床_分钟", "入睡_分钟", "核心睡眠_分钟", "深睡_分钟", "REM_分钟", "未分期_分钟", "清醒_分钟"], rows)

# 步行指标每日
rows = []
for day in ALL_DAYS:
    c = walk_cnt.get(day)
    if not c or c.get("speed", 0) == 0: continue
    def wavg(k):
        cc = c.get(k, 0)
        return round(walk_sum[day][k] / cc, 2) if cc else ""
    rows.append([day, wavg("speed"), wavg("step_len"), wavg("double_support"), wavg("asymmetry"),
                 c.get("speed", 0), c.get("double_support", 0), c.get("asymmetry", 0)])
write_csv(os.path.join(DIR_DAILY, "步行指标_每日.csv"),
          ["日期", "步行速度_kmh", "步长_cm", "步行双支撑_%", "步行不对称_%", "速度记录数", "双支撑记录数", "不对称记录数"], rows)

# 耳机时长每日（全时段）
rows = []
for day in ALL_DAYS:
    sec = hp_day.get(day, 0.0)
    rows.append([day, round(sec / 60.0, 1), round(sec / 3600.0, 2), hp_day_cnt.get(day, 0),
                 main_hp_dev(day) if sec > 0 else ""])
write_csv(os.path.join(DIR_DAILY, "耳机时长_每日.csv"),
          ["日期", "分钟", "小时", "记录条数", "主设备"], rows)

# ------------------------------------------------------------------
# 04-运动与身体
# ------------------------------------------------------------------
# 体能训练
rows = []
for w in sorted(workout_rows, key=lambda x: x["start"]):
    rows.append([w["day"], w["start"], w["end"], w["dur"], w["type"],
                 r2(w["active"]) if w["active"] != "" else "",
                 r2(w["distance"]) if w["distance"] != "" else "",
                 r2(w["basal"]) if w["basal"] != "" else "",
                 w["source"], w["brand"], w["extra"]])
write_csv(os.path.join(DIR_MOTION, "体能训练_明细.csv"),
          ["日期", "开始时间", "结束时间", "时长_分钟", "运动类型", "活动能量_kcal", "距离_km", "基础能量_kcal", "来源", "品牌", "备注"], rows)

# 活动摘要
rows = []
for a in sorted(activity_rows, key=lambda x: x["date"]):
    rows.append([a["date"], r2(a["active"]), r2(a["active_goal"]), r2(a["exercise"]), r2(a["exercise_goal"]),
                 r2(a["stand"]), r2(a["stand_goal"]), r2(a["move_min"]), r2(a["move_goal"])])
write_csv(os.path.join(DIR_MOTION, "活动摘要_每日.csv"),
          ["日期", "活动能量_kcal", "活动能量目标_kcal", "锻炼分钟", "锻炼目标分钟", "站立小时", "站立目标小时", "活动时长分钟", "活动时长目标分钟"], rows)

# 身体测量
rows = [[r["dt"].strftime("%Y-%m-%d %H:%M:%S"), r["metric"], fmt_val(r["value"]), r["unit"], r["source"]]
        for r in sorted(body_rows, key=lambda x: x["dt"])]
write_csv(os.path.join(DIR_MOTION, "身体测量_明细.csv"), ["时间", "指标", "数值", "单位", "来源"], rows)

# 体能指标
rows = [[r["dt"].strftime("%Y-%m-%d %H:%M:%S"), r["metric"], fmt_val(r["value"]), r["unit"], r["source"]]
        for r in sorted(fitness_rows, key=lambda x: x["dt"])]
write_csv(os.path.join(DIR_MOTION, "体能指标_明细.csv"), ["时间", "指标", "数值", "单位", "来源"], rows)

# 运动路线 GPX -> CSV
gpx_dir = os.path.join(BASE, "05-原始导出", "workout-routes")
route_rows = []
if os.path.isdir(gpx_dir):
    for fn in sorted(os.listdir(gpx_dir)):
        if not fn.lower().endswith(".gpx"): continue
        root = ET.parse(os.path.join(gpx_dir, fn)).getroot()
        for pt in root.iter():
            if pt.tag.split("}")[-1] != "trkpt": continue
            t = ""; ele = ""; ext = {}
            for ch in pt:
                tag = ch.tag.split("}")[-1]
                if tag == "time": t = (ch.text or "").strip()
                elif tag == "ele": ele = (ch.text or "").strip()
                elif tag == "extensions":
                    for e in ch:
                        ext[e.tag.split("}")[-1]] = (e.text or "").strip()
            route_rows.append([fn, t, pt.attrib.get("lat", ""), pt.attrib.get("lon", ""),
                               ele,
                               ext.get("speed", ""), ext.get("course", ""),
                               ext.get("hAcc", ""), ext.get("vAcc", "")])
write_csv(os.path.join(DIR_MOTION, "运动路线_明细.csv"),
          ["文件", "时间(UTC)", "纬度", "经度", "海拔_m", "速度_mps", "航向_度", "水平精度", "垂直精度"], route_rows)

# ------------------------------------------------------------------
# ------------------------------------------------------------------
# 生成通用字段说明（不含任何个人数据）
# ------------------------------------------------------------------
detail_index_lines = []
for t in TYPE_META:
    if t not in stats:
        continue
    slug, cn, _, note = TYPE_META[t]
    detail_index_lines.append("| `%s_明细.csv` | %s | %s | %s |" % (
        slug, cn, format(stats[t]["count"], ","), note or "-"))
detail_index = "\n".join(detail_index_lines)

guide = """# Apple 健康导出 · 整包拆解说明

> 本文件夹由 `parse_export.py` 自动拆解生成，**只读取本机的原始文件，不联网**。
> 输出为 UTF-8 带 BOM 的 CSV（Excel 可直接打开）。健康数据属于隐私数据，请勿随意分享。

## 一、目录结构

```
├── 00-数据总览.csv          ← 各类型记录数、时间范围
├── 00-说明.md                ← 本文件
├── 01-每日健康汇总.csv       ← 最常用的总表：步数/能量/距离/爬楼/心率/睡眠/耳机
├── 02-每日指标/              ← 每类指标单独的每日表
├── 03-分类明细/              ← 全量逐条记录：__NTYPES__ 种类型各一个 CSV + 心率去重表
├── 04-运动与身体/            ← 体能训练、活动摘要、身体测量、体能指标、运动路线
├── 05-原始导出/              ← 原始 zip / XML / CDA / GPX
└── parse_export.py           ← 重新导出后运行即可重算全部文件
```

## 二、03-分类明细 索引

| 文件 | 中文名 | 条数 | 备注 |
|---|---|---:|---|
__DETAIL_INDEX__
| `心率_去重明细.csv` | 心率（去重） | 见文件 | 按 (开始,结束,数值) 去重后按整点区间保留唯一值 |

## 三、口径与注意事项

1. **时区**：按导出文件原始时间携带的时区偏移解析，不做强制换算；输出为本地时间字符串。
2. **每日归属**：一般按 `开始时间` 所在自然日；**睡眠按醒来日期（结束时间）**归属；**耳机音频暴露跨午夜时按自然日拆分**。
3. **多来源不重复相加**：同一天同一指标可能来自 iPhone、手环、第三方 App 等多个来源，直接相加会重复。每日汇总表默认取主来源（`PRIMARY_SOURCE`），分来源数值保留在 `02-每日指标` 对应文件里。
4. **心率去重**：部分设备同步会产生完全重复的记录（同一区间同一数值）；按 `(开始,结束,数值)` 去重后单独输出 `心率_去重明细.csv`。
5. **百分比**：Apple 的 `步行双支撑占比`、`步行不对称占比`、`步行稳定性`、`体脂率` 原始值是 0-1 的小数，统一乘 100 以百分比显示。
6. **睡眠**：`卧床` 与 `核心/深睡/REM` 可能时间重叠，不能相加；`入睡_分钟` = 核心 + 深睡 + REM + 未分期。只有分期记录参与睡眠时长统计。
7. **耳机音频暴露**：只在耳机实际播放媒体音频时产生记录，不等于物理佩戴时间。
8. **空值**：每日表里空白 = 当天没有该来源记录；0 = 有记录且为 0。缺测日不补 0。

## 四、怎么更新

1. iPhone：设置 → 健康 → 账号头像 → 导出所有健康数据，解压得到 `导出.xml`、`export_cda.xml`、`workout-routes/`。
2. 覆盖 `05-原始导出/` 中对应文件（zip 也放进来留档）。
3. 在本文件夹运行 `python parse_export.py`（约几十秒）。若你的主设备名不是 `iPhone`，先设置 `HEALTH_PRIMARY_SOURCE`。
"""
guide = guide.replace("__DETAIL_INDEX__", detail_index).replace("__NTYPES__", str(len(TYPE_META)))
with open(os.path.join(BASE, "00-说明.md"), "w", encoding="utf-8") as f:
    f.write(guide)

print("完成：")
print("  时间范围:", earliest, "~", latest)
print("  原始记录:", sum(s['count'] for s in stats.values()), "条 /", len(stats), "种类型")
print("  输出目录:", BASE)
