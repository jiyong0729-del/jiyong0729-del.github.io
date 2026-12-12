# -*- coding: utf-8 -*-
"""수도권 66개 시군구 청년독립률 단계구분도 (choropleth)"""
import os
import geopandas as gpd
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib import font_manager, rcParams
from matplotlib.colors import LinearSegmentedColormap

HERE = os.path.dirname(os.path.abspath(__file__))

# 한글 폰트
fp = r"C:\Windows\Fonts\malgun.ttf"
font_manager.fontManager.addfont(fp)
rcParams['font.family'] = font_manager.FontProperties(fname=fp).get_name()
rcParams['axes.unicode_minus'] = False

# ---- 데이터 ----
df = pd.read_csv(os.path.join(HERE, "지도용_데이터.csv"))
df['시도2'] = df['행정코드'].astype(str).str[:2]  # 11 28 41
# 우리 시도코드 -> geojson 시도코드
SIDO_MAP = {'11':'11', '28':'23', '41':'31'}
df['gj_sido'] = df['시도2'].map(SIDO_MAP)

# ---- 지도 ----
g = gpd.read_file(os.path.join(HERE, "skorea_sigungu.json"))
g['sido'] = g['code'].str[:2]
g = g[g['sido'].isin(['11','23','31'])].copy()   # 수도권만

# 경기 '○○시○○구' -> '○○시'로 통합용 키 만들기
import re
def base_name(n):
    m = re.match(r'(.+?시)[가-힣]+구$', n)   # 예: 수원시장안구 -> 수원시
    if m: return m.group(1)
    return n
g['merge_name'] = g['name'].apply(base_name)
0729# 2018 지도의 옛 지명 -> 현재 지명 별칭 (인천 남구 = 미추홀구)
ALIAS = {('23','남구'): '미추홀구'}
g['merge_name'] = g.apply(lambda r: ALIAS.get((r['sido'], r['merge_name']), r['merge_name']), axis=1)
# 시 단위로 dissolve (시도+merge_name 기준)
g['key'] = g['sido'] + '_' + g['merge_name']
gd = g.dissolve(by='key', as_index=False, aggfunc='first')
gd['sido'] = gd['code'].str[:2]

# 우리 데이터 키
df['key'] = df['gj_sido'] + '_' + df['시군구']

merged = gd.merge(df, on='key', how='left')
missing = merged[merged['청년독립률(%)'].isna()]['name'].tolist()
print('매칭 안 됨(지도엔 있으나 데이터 없음):', len(missing))
# 데이터엔 있는데 지도에 못 붙은 것
unmatched_df = set(df['key']) - set(gd['key'])
print('데이터 중 지도 매칭 실패:', unmatched_df)

# 데이터 있는 수도권만 (66개)
plot = merged[merged['청년독립률(%)'].notna()].copy()
print('지도에 그릴 지역 수:', len(plot))

# ---- 색: 템플릿 틸 계열 ----
cmap = LinearSegmentedColormap.from_list(
    "teal", ["#EAF1F0", "#9CC3BC", "#5E8B7E", "#2E5B5E", "#1C3B3D"])

fig, ax = plt.subplots(1, 1, figsize=(9, 10), dpi=200)
plot.plot(column='청년독립률(%)', cmap=cmap, linewidth=0.5, edgecolor='white',
          ax=ax, legend=True,
          legend_kwds={'label': "청년 독립률 (%)", 'shrink': 0.5,
                       'orientation': 'vertical'})
# 경계 없는 수도권 외 지역은 그리지 않음
ax.set_axis_off()
ax.set_title("수도권 시군구 청년 독립률", fontsize=18, fontweight='bold', pad=14, color="#2A2F33")

# 최고/최저만 바깥으로 빼서 지시선 라벨 (겹침 방지)
annots = {
    '관악구': ('관악구 54.5% (최고)', (0.55, 0.62)),
    '과천시': ('과천시 6.8% (최저)', (0.75, -0.55)),
}
for _, r in plot.iterrows():
    nm = r['시군구']
    if nm in annots:
        text, (dx, dy) = annots[nm]
        c = r['geometry'].representative_point()
        ax.annotate(text, xy=(c.x, c.y),
                    xytext=(c.x + dx, c.y + dy),
                    ha='left', fontsize=11, color="#1C3B3D", fontweight='bold',
                    arrowprops=dict(arrowstyle='-', color="#1C3B3D", lw=1.0))

plt.tight_layout()
out = os.path.join(HERE, "images", "map_independence.png")
plt.savefig(out, bbox_inches='tight', dpi=200, facecolor='white')
print("SAVED:", out)
