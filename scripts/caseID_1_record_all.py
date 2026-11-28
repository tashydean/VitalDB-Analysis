import vitaldb
import pandas as pd
import numpy as np
import re
from pathlib import Path

# =====================================
# 0. 설정
# =====================================

CASE_ID = 1
OUTPUT = Path.cwd() / f"VitalDB_Case{CASE_ID}_Explorer.xlsx"

# =====================================
# 1. 데이터 불러오기
# =====================================

pd.read_pickle("data/cases.pkl")

clinical_all = pd.read_csv(
    "https://api.vitaldb.net/cases"
)

tracks_all = pd.read_csv(
    "https://api.vitaldb.net/trks"
)

labs_all = pd.read_csv(
    "https://api.vitaldb.net/labs"
)

# 해당 사례의 임상정보
clinical = clinical_all[
    clinical_all["caseid"] == CASE_ID
].copy()

# 해당 사례의 Track 목록
case_tracks = tracks_all[
    tracks_all["caseid"] == CASE_ID
].copy()

# 해당 사례의 검사 결과
case_labs = labs_all[
    labs_all["caseid"] == CASE_ID
].copy()

print("Clinical:", clinical.shape)
print("Tracks:", case_tracks.shape)
print("Labs:", case_labs.shape)

# =====================================
# 2. Track 종류 분류
# =====================================

def classify_track(name):
    name = str(name)

    if name.endswith("_WAV") or name in [
        "SNUADC/ART",
        "SNUADC/ECG_II",
        "SNUADC/ECG_V5",
        "SNUADC/PLETH"
    ]:
        return "Waveform"

    return "Numeric"

case_tracks["data_type"] = (
    case_tracks["tname"].apply(classify_track)
)

case_tracks["device"] = (
    case_tracks["tname"].str.split("/").str[0]
)

case_tracks["variable"] = (
    case_tracks["tname"].str.split("/").str[-1]
)

# =====================================
# 3. Track별 실제 데이터 불러오기
# =====================================

all_track_names = case_tracks["tname"].tolist()

# 모든 Track을 1초 간격으로 추출
# 원본 고주파 파형은 이 단계에서 다운샘플링됨
data = vitaldb.load_case(
    CASE_ID,
    all_track_names,
    interval=1
)

df = pd.DataFrame(
    data,
    columns=all_track_names
)

df.insert(
    0,
    "time_sec",
    np.arange(len(df))
)

# =====================================
# 4. Track별 데이터 품질 요약
# =====================================

quality = pd.DataFrame({
    "track": all_track_names,
    "device": case_tracks["device"].tolist(),
    "data_type": case_tracks["data_type"].tolist(),
    "observations": [
        df[t].count() for t in all_track_names
    ],
    "missing_count": [
        df[t].isna().sum() for t in all_track_names
    ],
    "missing_rate_pct": [
        round(df[t].isna().mean() * 100, 2)
        for t in all_track_names
    ],
    "minimum": [
        df[t].min() for t in all_track_names
    ],
    "maximum": [
        df[t].max() for t in all_track_names
    ],
    "mean": [
        df[t].mean() for t in all_track_names
    ]
})

# =====================================
# 5. 시간 정보
# =====================================

if len(clinical) > 0:
    time_cols = [
        c for c in clinical.columns
        if any(x in c.lower() for x in [
            "start", "end", "dur"
        ])
    ]

    time_info = clinical[
        ["caseid"] + time_cols
    ].copy()
else:
    time_info = pd.DataFrame()

# =====================================
# 6. Excel 출력
# =====================================

with pd.ExcelWriter(
    OUTPUT,
    engine="openpyxl"
) as writer:

    clinical.to_excel(
        writer,
        sheet_name="01_Clinical",
        index=False
    )

    case_tracks.to_excel(
        writer,
        sheet_name="02_Track_List",
        index=False
    )

    quality.to_excel(
        writer,
        sheet_name="07_Data_Quality",
        index=False
    )

    df.to_excel(
        writer,
        sheet_name="04_Numeric_Data",
        index=False
    )

    case_labs.to_excel(
        writer,
        sheet_name="06_Lab_Data",
        index=False
    )

    time_info.to_excel(
        writer,
        sheet_name="03_Time_Info",
        index=False
    )

    # Waveform은 1초 간격 추출값임을 명시
    waveform_summary = quality[
        quality["data_type"] == "Waveform"
    ].copy()

    waveform_summary.to_excel(
        writer,
        sheet_name="05_Waveform_Summary",
        index=False
    )

print("\nExcel 저장 완료!")
print(OUTPUT)
print("Numeric data shape:", df.shape)
print("Track count:", len(all_track_names))



import os
os.makedirs("data", exist_ok=True)
clinical_all.to_pickle("data/cases.pkl")
tracks_all.to_pickle("data/trks.pkl")
labs_all.to_pickle("data/labs.pkl")
df.to_pickle("data/case1_vital.pkl")