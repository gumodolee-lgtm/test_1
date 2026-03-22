# -*- coding: utf-8 -*-
"""
교구 출석 통계 자동 분석 스크립트
엑셀 파일(집계 데이터)을 읽어 출석 패턴을 분석하고 그래프와 리포트를 생성합니다.
"""

import os
import sys
import glob
import io

# Windows 콘솔 UTF-8 출력 설정
if sys.platform == 'win32':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib
import seaborn as sns
from datetime import datetime

# 한글 폰트 설정
matplotlib.rcParams['font.family'] = 'Malgun Gothic'
matplotlib.rcParams['axes.unicode_minus'] = False

# 경로 설정
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, 'data')
OUTPUT_DIR = os.path.join(BASE_DIR, 'output')
GRAPH_DIR = os.path.join(OUTPUT_DIR, 'graphs')

os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(GRAPH_DIR, exist_ok=True)


def find_excel_file():
    """data 폴더에서 엑셀 파일을 찾습니다."""
    patterns = ['*.xlsx', '*.xls', '*.csv']
    files = []
    for pattern in patterns:
        files.extend(glob.glob(os.path.join(DATA_DIR, pattern)))

    if not files:
        print("=" * 60)
        print("[오류] data/ 폴더에 엑셀 파일이 없습니다.")
        print(f"   파일을 이 경로에 넣어주세요: {DATA_DIR}")
        print("=" * 60)
        sys.exit(1)

    if len(files) == 1:
        print(f"[파일 발견] {os.path.basename(files[0])}")
        return files[0]

    print("[여러 파일 발견]")
    for i, f in enumerate(files, 1):
        print(f"   {i}. {os.path.basename(f)}")
    while True:
        try:
            choice = int(input("분석할 파일 번호를 선택하세요: ")) - 1
            if 0 <= choice < len(files):
                return files[choice]
        except (ValueError, EOFError):
            pass
        print("올바른 번호를 입력하세요.")


def load_and_parse(filepath):
    """엑셀 파일을 로드하고 섹션별로 파싱합니다."""
    raw = pd.read_excel(filepath, header=None)
    print(f"[로드 완료] {len(raw)}행 x {len(raw.columns)}열")

    data = {}

    # --- 섹션 1: 교구별 주간 출석 인원 (행 4~11) ---
    # 행 4: 헤더 (구분, 날짜들...)
    # 행 5~10: 교구별 데이터
    # 행 11: 주일합계

    # 날짜 추출 (행 4, 열 1~)
    dates = []
    for col_idx in range(1, len(raw.columns)):
        val = raw.iloc[4, col_idx]
        if pd.notna(val):
            try:
                dt = pd.to_datetime(val)
                dates.append((col_idx, dt.strftime('%m/%d')))
            except (ValueError, TypeError):
                pass

    if not dates:
        print("[오류] 날짜 데이터를 찾을 수 없습니다.")
        sys.exit(1)

    date_cols = [d[0] for d in dates]
    date_labels = [d[1] for d in dates]
    print(f"[날짜] {len(dates)}주 데이터 발견: {date_labels[0]} ~ {date_labels[-1]}")

    # 교구별 데이터 추출
    district_data = {}
    for row_idx in range(5, 11):
        name = str(raw.iloc[row_idx, 0]).strip()
        if pd.isna(raw.iloc[row_idx, 0]) or name == 'nan':
            continue
        values = []
        for col_idx in date_cols:
            val = raw.iloc[row_idx, col_idx]
            values.append(0 if pd.isna(val) else int(val))
        district_data[name] = values

    # 주일합계
    total_row = []
    for col_idx in date_cols:
        val = raw.iloc[11, col_idx]
        total_row.append(0 if pd.isna(val) else int(val))

    data['dates'] = date_labels
    data['date_cols'] = date_cols
    data['districts'] = district_data
    data['weekly_total'] = total_row

    # --- 섹션 2: 1부예배 연령대별 (행 14~18) ---
    service1 = {}
    for row_idx in range(14, 18):
        name = str(raw.iloc[row_idx, 0]).strip()
        if pd.isna(raw.iloc[row_idx, 0]) or name == 'nan':
            continue
        values = []
        for col_idx in date_cols:
            val = raw.iloc[row_idx, col_idx]
            values.append(0 if pd.isna(val) else int(val))
        service1[name] = values

    # 1부 합계
    service1_total = []
    for col_idx in date_cols:
        val = raw.iloc[18, col_idx]
        service1_total.append(0 if pd.isna(val) else int(val))

    data['service1'] = service1
    data['service1_total'] = service1_total

    # --- 섹션 3: 2부예배 연령대별 (행 21~25) ---
    service2 = {}
    for row_idx in range(21, 25):
        name = str(raw.iloc[row_idx, 0]).strip()
        if pd.isna(raw.iloc[row_idx, 0]) or name == 'nan':
            continue
        values = []
        for col_idx in date_cols:
            val = raw.iloc[row_idx, col_idx]
            values.append(0 if pd.isna(val) else int(val))
        service2[name] = values

    # 2부 합계
    service2_total = []
    for col_idx in date_cols:
        val = raw.iloc[25, col_idx]
        service2_total.append(0 if pd.isna(val) else int(val))

    data['service2'] = service2
    data['service2_total'] = service2_total

    # 예배 합계
    if len(raw) > 27:
        worship_total = []
        for col_idx in date_cols:
            val = raw.iloc[27, col_idx]
            worship_total.append(0 if pd.isna(val) else int(val))
        data['worship_total'] = worship_total

    # 출석 체크
    if len(raw) > 29:
        check_total = []
        for col_idx in date_cols:
            val = raw.iloc[29, col_idx]
            check_total.append(0 if pd.isna(val) else int(val))
        data['check_total'] = check_total

    return data


def analyze(data):
    """통계 분석을 수행합니다."""
    stats = {}
    dates = data['dates']
    districts = data['districts']
    weekly_total = data['weekly_total']

    # 전체 평균 출석
    valid_totals = [v for v in weekly_total if v > 0]
    stats['avg_total'] = np.mean(valid_totals) if valid_totals else 0
    stats['max_total'] = max(valid_totals) if valid_totals else 0
    stats['min_total'] = min(valid_totals) if valid_totals else 0
    stats['max_date'] = dates[weekly_total.index(stats['max_total'])] if valid_totals else '-'
    stats['min_date'] = dates[weekly_total.index(stats['min_total'])] if valid_totals else '-'

    # 교구별 평균
    district_avg = {}
    district_trend = {}  # 증감 추세
    for name, values in districts.items():
        valid = [v for v in values if v > 0]
        district_avg[name] = np.mean(valid) if valid else 0

        # 최근 4주 vs 이전 4주 비교 (유효 데이터만)
        valid_values = [(i, v) for i, v in enumerate(values) if v > 0]
        if len(valid_values) >= 8:
            recent = [v for _, v in valid_values[-4:]]
            previous = [v for _, v in valid_values[-8:-4]]
            change = np.mean(recent) - np.mean(previous)
            change_pct = (change / np.mean(previous) * 100) if np.mean(previous) > 0 else 0
            district_trend[name] = {'change': change, 'change_pct': round(change_pct, 1)}
        else:
            district_trend[name] = {'change': 0, 'change_pct': 0}

    stats['district_avg'] = district_avg
    stats['district_trend'] = district_trend

    # 전체 추세 (최근 4주 vs 이전 4주)
    valid_weekly = [(i, v) for i, v in enumerate(weekly_total) if v > 0]
    if len(valid_weekly) >= 8:
        recent = [v for _, v in valid_weekly[-4:]]
        previous = [v for _, v in valid_weekly[-8:-4]]
        stats['overall_trend'] = round(np.mean(recent) - np.mean(previous), 1)
        stats['overall_trend_pct'] = round((stats['overall_trend'] / np.mean(previous) * 100), 1)
    else:
        stats['overall_trend'] = 0
        stats['overall_trend_pct'] = 0

    # 교구별 비율 (전체 대비)
    total_avg = sum(district_avg.values())
    district_ratio = {}
    for name, avg in district_avg.items():
        district_ratio[name] = round(avg / total_avg * 100, 1) if total_avg > 0 else 0
    stats['district_ratio'] = district_ratio

    return stats


def create_graphs(data, stats):
    """그래프를 생성합니다."""
    dates = data['dates']
    districts = data['districts']
    weekly_total = data['weekly_total']
    fig_paths = []

    # === 1. 주간 전체 출석 추이 ===
    fig, ax = plt.subplots(figsize=(13, 5))
    ax.plot(range(len(dates)), weekly_total, marker='o', linewidth=2.5, color='#1976D2',
            markersize=8, label='주일 합계')
    ax.axhline(y=stats['avg_total'], color='#F44336', linestyle='--', linewidth=1.5,
               label=f'평균: {stats["avg_total"]:.0f}명')
    ax.fill_between(range(len(dates)), weekly_total, alpha=0.1, color='#1976D2')
    ax.set_title('주간 전체 출석 추이', fontsize=18, fontweight='bold', pad=15)
    ax.set_xlabel('날짜', fontsize=12)
    ax.set_ylabel('출석 인원', fontsize=12)
    ax.set_xticks(range(len(dates)))
    ax.set_xticklabels(dates, rotation=45, fontsize=10)
    ax.legend(fontsize=11)
    ax.grid(True, alpha=0.3)
    for i, v in enumerate(weekly_total):
        if v > 0:
            ax.annotate(str(v), (i, v), textcoords="offset points", xytext=(0, 10),
                        ha='center', fontsize=9, color='#333')
    plt.tight_layout()
    path = os.path.join(GRAPH_DIR, '1_주간출석추이.png')
    fig.savefig(path, dpi=150)
    fig_paths.append(path)
    plt.close()

    # === 2. 교구별 주간 출석 추이 ===
    fig, ax = plt.subplots(figsize=(13, 6))
    colors = ['#1976D2', '#F44336', '#4CAF50', '#FF9800', '#9C27B0', '#00BCD4']
    for idx, (name, values) in enumerate(districts.items()):
        color = colors[idx % len(colors)]
        ax.plot(range(len(dates)), values, marker='o', linewidth=2, label=name,
                color=color, markersize=6)
    ax.set_title('교구별 주간 출석 추이', fontsize=18, fontweight='bold', pad=15)
    ax.set_xlabel('날짜', fontsize=12)
    ax.set_ylabel('출석 인원', fontsize=12)
    ax.set_xticks(range(len(dates)))
    ax.set_xticklabels(dates, rotation=45, fontsize=10)
    ax.legend(fontsize=10, loc='upper right')
    ax.grid(True, alpha=0.3)
    plt.tight_layout()
    path = os.path.join(GRAPH_DIR, '2_교구별출석추이.png')
    fig.savefig(path, dpi=150)
    fig_paths.append(path)
    plt.close()

    # === 3. 교구별 평균 출석 비교 (가로 바 차트) ===
    fig, ax = plt.subplots(figsize=(10, 5))
    names = list(stats['district_avg'].keys())
    avgs = list(stats['district_avg'].values())
    sorted_pairs = sorted(zip(names, avgs), key=lambda x: x[1])
    names = [p[0] for p in sorted_pairs]
    avgs = [p[1] for p in sorted_pairs]
    bar_colors = ['#F44336' if v < 20 else '#FF9800' if v < 50 else '#4CAF50' for v in avgs]
    bars = ax.barh(names, avgs, color=bar_colors, edgecolor='white', height=0.6)
    for bar, val in zip(bars, avgs):
        ax.text(bar.get_width() + 2, bar.get_y() + bar.get_height() / 2,
                f'{val:.0f}명', va='center', fontsize=11, fontweight='bold')
    ax.set_title('교구별 평균 출석 인원', fontsize=18, fontweight='bold', pad=15)
    ax.set_xlabel('평균 출석 인원', fontsize=12)
    ax.grid(True, axis='x', alpha=0.3)
    plt.tight_layout()
    path = os.path.join(GRAPH_DIR, '3_교구별평균출석.png')
    fig.savefig(path, dpi=150)
    fig_paths.append(path)
    plt.close()

    # === 4. 교구별 비율 (파이 차트) ===
    fig, ax = plt.subplots(figsize=(8, 8))
    ratio_names = list(stats['district_ratio'].keys())
    ratio_vals = [stats['district_avg'][n] for n in ratio_names]
    pie_colors = colors[:len(ratio_names)]
    wedges, texts, autotexts = ax.pie(ratio_vals, labels=ratio_names, colors=pie_colors,
                                       autopct='%1.1f%%', startangle=90,
                                       textprops={'fontsize': 12})
    for autotext in autotexts:
        autotext.set_fontweight('bold')
    ax.set_title('교구별 출석 비율', fontsize=18, fontweight='bold', pad=15)
    plt.tight_layout()
    path = os.path.join(GRAPH_DIR, '4_교구별비율.png')
    fig.savefig(path, dpi=150)
    fig_paths.append(path)
    plt.close()

    # === 5. 교구별 최근 추세 (증감) ===
    fig, ax = plt.subplots(figsize=(10, 5))
    trend_names = list(stats['district_trend'].keys())
    trend_vals = [stats['district_trend'][n]['change'] for n in trend_names]
    trend_pcts = [stats['district_trend'][n]['change_pct'] for n in trend_names]
    bar_colors = ['#4CAF50' if v >= 0 else '#F44336' for v in trend_vals]
    bars = ax.bar(trend_names, trend_vals, color=bar_colors, edgecolor='white', width=0.6)
    for bar, val, pct in zip(bars, trend_vals, trend_pcts):
        y_pos = bar.get_height() + 0.5 if val >= 0 else bar.get_height() - 1.5
        sign = '+' if pct >= 0 else ''
        ax.text(bar.get_x() + bar.get_width() / 2, y_pos,
                f'{sign}{pct}%', ha='center', fontsize=11, fontweight='bold')
    ax.set_title('교구별 최근 추세 (최근4주 vs 이전4주)', fontsize=18, fontweight='bold', pad=15)
    ax.set_ylabel('인원 변화', fontsize=12)
    ax.axhline(y=0, color='black', linewidth=0.8)
    ax.grid(True, axis='y', alpha=0.3)
    plt.tight_layout()
    path = os.path.join(GRAPH_DIR, '5_교구별추세.png')
    fig.savefig(path, dpi=150)
    fig_paths.append(path)
    plt.close()

    # === 6. 예배별 출석 비교 (1부 vs 2부) ===
    if data.get('service1_total') and data.get('service2_total'):
        fig, ax = plt.subplots(figsize=(13, 5))
        s1 = data['service1_total']
        s2 = data['service2_total']
        x = range(len(dates))
        width = 0.35
        ax.bar([i - width/2 for i in x], s1, width, label='1부예배', color='#1976D2', alpha=0.85)
        ax.bar([i + width/2 for i in x], s2, width, label='2부예배', color='#F44336', alpha=0.85)
        ax.set_title('예배별 출석 비교 (1부 vs 2부)', fontsize=18, fontweight='bold', pad=15)
        ax.set_xlabel('날짜', fontsize=12)
        ax.set_ylabel('출석 인원', fontsize=12)
        ax.set_xticks(range(len(dates)))
        ax.set_xticklabels(dates, rotation=45, fontsize=10)
        ax.legend(fontsize=11)
        ax.grid(True, axis='y', alpha=0.3)
        plt.tight_layout()
        path = os.path.join(GRAPH_DIR, '6_예배별비교.png')
        fig.savefig(path, dpi=150)
        fig_paths.append(path)
        plt.close()

    print(f"\n[그래프] {len(fig_paths)}개 생성 완료 -> {GRAPH_DIR}")
    return fig_paths


def generate_report(data, stats):
    """분석 리포트를 생성합니다."""
    dates = data['dates']
    districts = data['districts']
    weekly_total = data['weekly_total']

    lines = []
    lines.append("=" * 60)
    lines.append("    교구 출석 통계 분석 리포트")
    lines.append(f"    생성일: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    lines.append(f"    분석 기간: {dates[0]} ~ {dates[-1]} ({len(dates)}주)")
    lines.append("=" * 60)

    # 1. 전체 요약
    lines.append("\n[1] 전체 요약")
    lines.append(f"    평균 출석: {stats['avg_total']:.0f}명")
    lines.append(f"    최대 출석: {stats['max_total']}명 ({stats['max_date']})")
    lines.append(f"    최소 출석: {stats['min_total']}명 ({stats['min_date']})")
    trend_sign = '+' if stats['overall_trend'] >= 0 else ''
    lines.append(f"    최근 추세: {trend_sign}{stats['overall_trend']:.0f}명 ({trend_sign}{stats['overall_trend_pct']}%)")

    # 2. 교구별 현황
    lines.append("\n[2] 교구별 현황")
    lines.append(f"    {'교구':<10} {'평균출석':>8} {'비율':>7} {'추세':>10}")
    lines.append("    " + "-" * 40)

    sorted_districts = sorted(stats['district_avg'].items(), key=lambda x: x[1], reverse=True)
    for name, avg in sorted_districts:
        ratio = stats['district_ratio'][name]
        trend = stats['district_trend'][name]
        t_sign = '+' if trend['change_pct'] >= 0 else ''
        lines.append(f"    {name:<10} {avg:>7.0f}명 {ratio:>6.1f}% {t_sign}{trend['change_pct']:>7.1f}%")

    # 3. 주간 출석 데이터
    lines.append("\n[3] 주간 출석 상세")
    header = f"    {'날짜':<8}"
    for name in districts:
        header += f" {name:>6}"
    header += f" {'합계':>7}"
    lines.append(header)
    lines.append("    " + "-" * (8 + 7 * len(districts) + 8))

    for i, date in enumerate(dates):
        row = f"    {date:<8}"
        for name, values in districts.items():
            row += f" {values[i]:>6}"
        row += f" {weekly_total[i]:>7}"
        lines.append(row)

    # 4. 전략 제안
    lines.append("\n" + "=" * 60)
    lines.append("    전략 제안")
    lines.append("=" * 60)

    # 성장 교구 vs 감소 교구
    growing = [(n, t) for n, t in stats['district_trend'].items() if t['change_pct'] > 0]
    declining = [(n, t) for n, t in stats['district_trend'].items() if t['change_pct'] < 0]

    if growing:
        lines.append("\n[성장 교구]")
        for name, trend in growing:
            lines.append(f"    {name}: +{trend['change_pct']}% 증가")
        lines.append("    -> 성장 요인 분석 및 다른 교구 벤치마킹 추천")

    if declining:
        lines.append("\n[감소 교구]")
        for name, trend in declining:
            lines.append(f"    {name}: {trend['change_pct']}% 감소")
        lines.append("    -> 감소 원인 파악 필요 (심방, 관계 강화, 프로그램 점검)")

    # 전체 추세 기반 제안
    lines.append("\n[전체 전략 제안]")
    if stats['overall_trend'] > 0:
        lines.append("    * 전체적으로 출석이 증가하는 추세입니다.")
        lines.append("    * 현재 전략을 유지하면서 신규 성도 정착에 집중하세요.")
    elif stats['overall_trend'] < 0:
        lines.append("    * 전체적으로 출석이 감소하는 추세입니다.")
        lines.append("    * 감소 교구를 집중 관리하고, 장기 결석자 심방을 강화하세요.")
    else:
        lines.append("    * 출석이 안정적으로 유지되고 있습니다.")

    # 교구별 맞춤 제안
    lines.append("\n[교구별 맞춤 제안]")
    for name, avg in sorted_districts:
        trend = stats['district_trend'][name]
        if avg < 20:
            lines.append(f"    {name} (평균 {avg:.0f}명)")
            lines.append(f"      -> 소규모 교구: 개인별 밀착 관리, 1:1 양육 추천")
        elif avg < 50:
            lines.append(f"    {name} (평균 {avg:.0f}명)")
            lines.append(f"      -> 중규모 교구: 소그룹 활성화, 새가족 환영 강화")
        else:
            lines.append(f"    {name} (평균 {avg:.0f}명)")
            lines.append(f"      -> 대규모 교구: 리더 양성, 교구 세분화 검토")

        if trend['change_pct'] < -5:
            lines.append(f"      [주의] 최근 {trend['change_pct']}% 감소 - 긴급 점검 필요")

    report_text = '\n'.join(lines)

    # 리포트 저장
    report_path = os.path.join(OUTPUT_DIR, 'report.txt')
    with open(report_path, 'w', encoding='utf-8') as f:
        f.write(report_text)

    # 요약 CSV 저장
    csv_data = []
    for i, date in enumerate(dates):
        row = {'날짜': date}
        for name, values in data['districts'].items():
            row[name] = values[i]
        row['합계'] = data['weekly_total'][i]
        csv_data.append(row)
    csv_df = pd.DataFrame(csv_data)
    csv_path = os.path.join(OUTPUT_DIR, 'summary.csv')
    csv_df.to_csv(csv_path, index=False, encoding='utf-8-sig')

    print(f"\n[리포트 저장] {report_path}")
    print(f"[CSV 저장] {csv_path}")

    return report_text


def main():
    print("\n" + "=" * 60)
    print("    교구 출석 통계 자동 분석 시스템")
    print("=" * 60)

    # 1. 파일 찾기
    filepath = find_excel_file()

    # 2. 데이터 파싱
    data = load_and_parse(filepath)

    # 3. 분석
    stats = analyze(data)

    # 4. 그래프 생성
    create_graphs(data, stats)

    # 5. 리포트 생성
    report = generate_report(data, stats)

    print("\n" + report)
    print("\n" + "=" * 60)
    print("    분석 완료!")
    print(f"    결과 폴더: {OUTPUT_DIR}")
    print("=" * 60)


if __name__ == '__main__':
    main()
