import os
from statistics import mean, median, stdev

import matplotlib
matplotlib.use('Agg')
from matplotlib import font_manager
import matplotlib.pyplot as plt
import numpy as np
from matplotlib.transforms import blended_transform_factory

from scipy import stats as sps

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

INK = '#1D1D1F'
GRAY = '#86868B'
SOFT = '#D2D2D7'
BLUE = '#0071E3'
GRID = '#E5E5EA'
CARD = '#F5F5F7'
WHITE = '#FFFFFF'
MINUS = '\u2212'

FONT_DIR = r'C:\Windows\Fonts'
FONT_CANDIDATES = ['Pretendard', 'Apple SD Gothic Neo', 'Malgun Gothic', 'NanumGothic', 'Noto Sans CJK KR']
FONT_PATTERNS = {
    'Pretendard': ['pretendard'],
    'Apple SD Gothic Neo': ['applesd'],
    'Malgun Gothic': ['malgun'],
    'NanumGothic': ['nanumgothic'],
    'Noto Sans CJK KR': ['notosans'],
}


def pick_font():
    if os.path.isdir(FONT_DIR):
        for fn in os.listdir(FONT_DIR):
            low = fn.lower()
            if not (low.endswith('.ttf') or low.endswith('.otf')):
                continue
            if any(p in low for pats in FONT_PATTERNS.values() for p in pats):
                try:
                    font_manager.fontManager.addfont(os.path.join(FONT_DIR, fn))
                except Exception:
                    pass
    installed = {f.name for f in font_manager.fontManager.ttflist}
    for c in FONT_CANDIDATES:
        if c in installed:
            return c
    return 'Malgun Gothic'


FONT = pick_font()
plt.rcParams['font.family'] = 'sans-serif'
plt.rcParams['font.sans-serif'] = [FONT, 'Malgun Gothic', 'DejaVu Sans']
plt.rcParams['axes.unicode_minus'] = False

blind = [2] * 1 + [3] * 4 + [4] * 9 + [5] * 6
a_fin = [1] * 5 + [2] * 7 + [3] * 5 + [4] * 2 + [5] * 1
b_fin = [2] * 2 + [3] * 4 + [4] * 8 + [5] * 6

m_bl, md_bl, sd_bl = mean(blind), median(blind), stdev(blind)
m_a, md_a, sd_a = mean(a_fin), median(a_fin), stdev(a_fin)
m_b, md_b, sd_b = mean(b_fin), median(b_fin), stdev(b_fin)

fav_bl = sum(1 for v in blind if v >= 4)
rej_bl = sum(1 for v in blind if v <= 2)
fav_a = sum(1 for v in a_fin if v >= 4)
rej_a = sum(1 for v in a_fin if v <= 2)
fav_b = sum(1 for v in b_fin if v >= 4)
rej_b = sum(1 for v in b_fin if v <= 2)

z_a = (m_a - m_bl) / sd_bl
z_b = (m_b - m_bl) / sd_bl

t_ab_res = sps.ttest_ind(a_fin, b_fin, equal_var=False)
t_ab, p_ab = abs(t_ab_res.statistic), t_ab_res.pvalue
t_bl_res = sps.ttest_ind(blind, b_fin, equal_var=False)
t_bl_b, p_bl_b = t_bl_res.statistic, t_bl_res.pvalue


def fmt_p(p):
    if p < 0.001:
        return 'p < 0.001'
    if p < 0.01:
        return f'p = {p:.3f}'
    return f'p = {p:.2f}'


assert round(m_bl, 2) == 4.00 and round(md_bl, 2) == 4.00 and round(sd_bl, 2) == 0.86
assert round(m_a, 2) == 2.35 and round(md_a, 2) == 2.00 and round(sd_a, 2) == 1.14
assert round(m_b, 2) == 3.90 and round(md_b, 2) == 4.00 and round(sd_b, 2) == 0.97
assert round(z_a, 2) == -1.92 and round(z_b, 2) == -0.12
assert round(t_ab, 2) == 4.64 and round(t_bl_b, 2) == 0.35
assert (fav_bl, rej_bl, fav_a, rej_a, fav_b, rej_b) == (15, 1, 3, 12, 14, 2)

S = {
    'm_bl': f'{m_bl:.2f}', 'md_bl': f'{md_bl:.2f}', 'sd_bl': f'{sd_bl:.2f}',
    'm_a': f'{m_a:.2f}', 'md_a': f'{md_a:.2f}', 'sd_a': f'{sd_a:.2f}',
    'm_b': f'{m_b:.2f}', 'md_b': f'{md_b:.2f}', 'sd_b': f'{sd_b:.2f}',
    'z_a': f'{z_a:.2f}'.replace('-', MINUS), 'z_b': f'{z_b:.2f}'.replace('-', MINUS),
    't_ab': f't = {t_ab:.2f}, {fmt_p(p_ab)}', 't_bl': f't = {t_bl_b:.2f}, {fmt_p(p_bl_b)}',
    'pct_a_rej': f'{rej_a / 20 * 100:.0f}', 'pct_b_rej': f'{rej_b / 20 * 100:.0f}',
    'pct_a_fav': f'{fav_a / 20 * 100:.0f}', 'pct_b_fav': f'{fav_b / 20 * 100:.0f}',
    'pct_bl_fav': f'{fav_bl / 20 * 100:.0f}', 'pct_bl_rej': f'{rej_bl / 20 * 100:.0f}',
}

bl_c = [blind.count(v) for v in range(1, 6)]
a_c = [a_fin.count(v) for v in range(1, 6)]
b_c = [b_fin.count(v) for v in range(1, 6)]

CHART1 = 'chart1_reaction.png'
CHART2 = 'chart2_ab_result.png'
CHART3 = 'chart3_distribution.png'
PPTX = 'ai_music_apple_keynote.pptx'


def style_ax(ax, grid_axis='y'):
    for sp in ('top', 'right'):
        ax.spines[sp].set_visible(False)
    for sp in ('left', 'bottom'):
        ax.spines[sp].set_color(SOFT)
        ax.spines[sp].set_linewidth(0.9)
    ax.tick_params(colors=GRAY, length=3.5, labelsize=9.5)
    ax.set_facecolor(CARD)
    ax.grid(axis=grid_axis, color=GRID, linewidth=0.8, zorder=0)
    ax.set_axisbelow(True)


def make_chart1(path):
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.53, 3.63))
    fig.patch.set_facecolor(CARD)
    fig.subplots_adjust(left=0.10, right=0.985, top=0.80, bottom=0.26, wspace=0.50)
    style_ax(ax1)
    style_ax(ax2, grid_axis='x')

    cats = ['사후 인지\n(인간 영역 혼입)', '전면 표기\n(버추얼·AI 태그)']
    vals = [56.0, 14.0]
    colors = [GRAY, SOFT]
    bars = ax1.bar(cats, vals, width=0.62, color=colors, zorder=3)
    ax1.set_ylim(0, 70)
    ax1.set_yticks(range(0, 71, 10))
    ax1.set_ylabel('부정 반응 비율 (%)', fontsize=10, color=INK)
    ax1.set_title('노출 유형별 부정 반응 비율', fontsize=13, fontweight='bold', color=INK, loc='left', pad=8)
    for b, v in zip(bars, vals):
        ax1.text(b.get_x() + b.get_width() / 2, v + 1.2, f'{v:.1f}%', ha='center', va='bottom',
                 fontsize=12, fontweight='bold', color=INK)

    reasons = [('인간 영역 침범·기만감', '인간 영역 침범\n·기만감'), ('기계음·음질 어색함', '기계음·\n음질 어색함'), ('기타', '기타')]
    rvals = [69.0, 20.8, 10.1]
    rcolors = [BLUE, SOFT, SOFT]
    ypos = [2, 1, 0]
    ax2.barh(ypos, rvals, height=0.55, color=rcolors, zorder=3)
    ax2.set_xlim(0, 85)
    ax2.set_xticks(range(0, 86, 10))
    ax2.set_yticks([])
    ax2.set_ylim(-0.75, 2.75)
    ax2.set_xlabel('부정 반응 비율 (%)', fontsize=10, color=INK)
    ax2.set_title('부정 반응 사유 — 값 순 정렬(내림차순)', fontsize=13, fontweight='bold', color=INK, loc='left', pad=8)
    for y, v in zip(ypos, rvals):
        ax2.text(v + 1.8, y, f'{v:.1f}%', ha='left', va='center', fontsize=12, fontweight='bold', color=INK)
    for y, lab in zip(ypos, [r[1] for r in reasons]):
        ax2.text(-2, y, lab, ha='right', va='center', fontsize=9, color=INK, clip_on=False)

    fig.text(0.28, 0.055, '정렬 기준: 노출 유형 · 각 n=300 · 시뮬레이션 관찰 표본(댓글)',
             ha='center', fontsize=8, color=GRAY)
    fig.text(0.74, 0.055, '정렬 기준: 값 순(내림차순) · n=168 · 시뮬레이션 관찰 표본(댓글)',
             ha='center', fontsize=8, color=GRAY)
    fig.savefig(path, dpi=300)
    plt.close(fig)


def make_chart2(path):
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.08, 3.42),
                                   gridspec_kw={'width_ratios': [1.35, 1.0]})
    fig.patch.set_facecolor(CARD)
    fig.subplots_adjust(left=0.11, right=0.985, top=0.80, bottom=0.36, wspace=0.32)
    style_ax(ax1)
    style_ax(ax2)

    names = ['블라인드 1차', 'A 사후 고지', 'B 사전 페르소나']
    means = [m_bl, m_a, m_b]
    meds = [md_bl, md_a, md_b]
    sds = [sd_bl, sd_a, sd_b]
    bar_colors = [SOFT, GRAY, BLUE]
    z_labs = ['z = 0.00 (기준)', f'z = {z_a:.2f}', f'z = {z_b:.2f}']
    z_colors = [GRAY, GRAY, BLUE]
    bars = ax1.bar(names, means, width=0.6, color=bar_colors, zorder=3)
    ax1.set_ylim(0, 5.5)
    ax1.set_yticks(range(0, 6))
    ax1.set_xticks([])
    ax1.set_ylabel('평균 호감도 (점)', fontsize=10, color=INK)
    ax1.set_title('조건별 평균 호감도 (5점 척도)', fontsize=13, fontweight='bold', color=INK, loc='left', pad=8)
    ax1.set_xlim(-0.55, 2.55)
    trans1 = blended_transform_factory(ax1.transData, ax1.transAxes)
    for i, (v, md, sd) in enumerate(zip(means, meds, sds)):
        ax1.text(i, v + 0.14, f'{v:.2f}', ha='center', va='bottom', fontsize=11.5,
                 fontweight='bold', color=INK)
        ax1.text(i, v + 0.50, z_labs[i], ha='center', va='bottom', fontsize=7, color=z_colors[i])
        ax1.text(i, -0.10, names[i], ha='center', va='top', fontsize=9.5, color=INK, transform=trans1)
        ax1.text(i, -0.27, f'Md {md:.2f}', ha='center', va='top', fontsize=7, color=GRAY, transform=trans1)
        ax1.text(i, -0.44, f'SD {sd:.2f} · n=20', ha='center', va='top', fontsize=7, color=GRAY, transform=trans1)

    save_names = ['A 사후 고지', 'B 사전 페르소나']
    save_vals = [20, 65]
    save_colors = [GRAY, BLUE]
    save_labs = ['20%\n(4명)', '65%\n(13명)']
    sbars = ax2.bar(save_names, save_vals, width=0.55, color=save_colors, zorder=3)
    ax2.set_ylim(0, 80)
    ax2.set_yticks(range(0, 81, 10))
    ax2.set_xticks([])
    ax2.set_xlim(-0.6, 1.6)
    ax2.set_ylabel('저장 의향 (%)', fontsize=10, color=INK)
    ax2.set_title('재생목록 저장 의향', fontsize=13, fontweight='bold', color=INK, loc='left', pad=8)
    for i, v in enumerate(save_vals):
        ax2.text(i, v + 1.5, save_labs[i], ha='center', va='bottom', fontsize=11.5,
                 fontweight='bold', color=INK)
    trans2 = blended_transform_factory(ax2.transData, ax2.transAxes)
    for i, nm in enumerate(save_names):
        ax2.text(i, -0.10, nm, ha='center', va='top', fontsize=9.5, color=INK, transform=trans2)
        ax2.text(i, -0.27, 'n=20', ha='center', va='top', fontsize=7, color=GRAY, transform=trans2)

    c1 = (ax1.get_position().x0 + ax1.get_position().x1) / 2
    c2 = (ax2.get_position().x0 + ax2.get_position().x1) / 2
    fig.text(c1, 0.095, '각 n=20 · 시뮬레이션 설문 · 정렬: 실험 순서(블라인드 → A → B)',
             ha='center', fontsize=8, color=GRAY)
    fig.text(c1, 0.028, f'z-점수 기준: 블라인드 1차 (평균 {S["m_bl"]} · SD {S["sd_bl"]})',
             ha='center', fontsize=8, color=GRAY)
    fig.text(c2, 0.028, '정렬: 실험 그룹(A → B) · 각 n=20 · 시뮬레이션 설문',
             ha='center', fontsize=8, color=GRAY)
    fig.savefig(path, dpi=300)
    plt.close(fig)


def make_chart3(path):
    fig, ax = plt.subplots(figsize=(7.53, 3.63))
    fig.patch.set_facecolor(CARD)
    fig.subplots_adjust(left=0.10, right=0.985, top=0.80, bottom=0.22)
    style_ax(ax)

    x = np.arange(5)
    w = 0.27
    series = [
        ('블라인드 1차', bl_c, SOFT),
        ('A 사후 고지', a_c, GRAY),
        ('B 사전 페르소나', b_c, BLUE),
    ]
    for off, (nm, cnt, col) in enumerate(series):
        bars = ax.bar(x + (off - 1) * w, cnt, width=w, color=col, zorder=3,
                      label=f'{nm} (n=20)')
        for b, v in zip(bars, cnt):
            if v:
                ax.text(b.get_x() + b.get_width() / 2, v + 0.15, str(v), ha='center',
                        va='bottom', fontsize=7.5, color=INK)
    ax.set_ylim(0, 11)
    ax.set_yticks(range(0, 12, 2))
    ax.set_ylabel('응답 인원 (명)', fontsize=10, color=INK)
    ax.set_xlabel('호감도 점수 (점)', fontsize=10, color=INK)
    ax.set_xticks(x)
    ax.set_xticklabels(['1점', '2점', '3점', '4점', '5점'])
    ax.set_title('호감도 점수별 응답 인원 분포 (5점 척도)', fontsize=13, fontweight='bold',
                 color=INK, loc='left', pad=8)
    ax.legend(loc='upper right', frameon=False, fontsize=8.5, handlelength=1.1)
    fig.text(0.5, 0.045,
             f'정렬 기준: 점수 오름차순 · 각 n=20 · 시뮬레이션 설문 · A 1~2점 {rej_a}명({S["pct_a_rej"]}%) vs B 4~5점 {fav_b}명({S["pct_b_fav"]}%)',
             ha='center', fontsize=8, color=GRAY)
    fig.savefig(path, dpi=300)
    plt.close(fig)


def style_run(r, text, size, bold, color, font=FONT):
    r.text = text
    f = r.font
    f.name = font
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = RGBColor.from_string(color.lstrip('#'))
    rPr = r._r.get_or_add_rPr()
    for tag in ('a:ea', 'a:cs'):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set('typeface', font)


def add_text(slide, x, y, w, h, paras, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = para.get('align', align)
        p.space_before = Pt(para.get('sb', 0))
        p.space_after = Pt(para.get('sa', 0))
        p.line_spacing = para.get('ls', 1.06)
        for run in para['runs']:
            style_run(p.add_run(), run[0], run[1], run[2], run[3])
    return tb


def add_card(slide, x, y, w, h, fill=CARD):
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.adjustments[0] = 0.04
    shp.fill.solid()
    shp.fill.fore_color.rgb = RGBColor.from_string(fill.lstrip('#'))
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def card_text(slide, x, y, w, h, paras):
    add_text(slide, x + 0.28, y + 0.26, w - 0.56, h - 0.52, paras)


prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def new_slide():
    return prs.slides.add_slide(BLANK)


def add_footer(slide, idx):
    txt = f'{idx} / 10   *보도 사례: 채널A(2026.11.30) | 정량 분석: 시뮬레이션 데이터(댓글 n=600, 설문 N=40)'
    add_text(slide, 0.7, 7.13, 11.93, 0.28, [{'runs': [(txt, 9.5, False, GRAY)], 'align': PP_ALIGN.RIGHT}])


def add_eyebrow(slide, txt):
    add_text(slide, 0.7, 0.42, 11.93, 0.28, [{'runs': [(txt, 11, True, BLUE)]}])


def add_headline(slide, txt):
    add_text(slide, 0.7, 0.74, 11.93, 0.95, [{'runs': [(txt, 25, True, INK)]}])


def add_notes(slide, txt):
    slide.notes_slide.notes_text_frame.text = txt


def K(text, color=INK, size=12):
    return {'runs': [(text, size, True, color)], 'sa': 6}


def B(text, size=11):
    return {'runs': [(text, size, False, INK)], 'sa': 3}


def G(text, size=10.5):
    return {'runs': [(text, size, False, GRAY)], 'sa': 3}


def BL(text, size=11):
    return {'runs': [(text, size, True, BLUE)], 'sa': 3}


def SP(pts=8):
    return {'runs': [('', 8, False, INK)], 'sa': pts}


NOTES = {
    1: '안녕하세요. 오늘 발표는 AI 음악에 대한 거부감이 정말 기계음 때문인지, 아니면 속았다는 기분 때문인지를 데이터로 확인하고, 유튜브 채널 운영 의사결정으로 이어가는 내용입니다. 먼저 수집 설계부터 살펴보겠습니다.',
    2: '데이터를 모으기 전에 의사결정 질문을 명확히 하고, 거부감을 댓글 부정 비율과 5점 호감도, 재생목록 저장 의향이라는 세 지표로 조작적으로 정의했습니다. 다만 30초 단기 청취 기준이라 장기 시청 지속시간은 포착하지 못한다는 한계를 미리 명시했습니다.',
    3: '2026년 11월 30일 채널A 보도에 따르면, AI 제작 곡 꿈꾸던 어른이 되었나요가 멜론에 이어 인기가요 1위를 차지했습니다. 하지만 발표 직후 무대 위 가수들은 말을 잇지 못했고, 김재중 씨는 진짜 1위는 무대 위 가수분들이라는 비판적 입장을 밝혔습니다. 여론이 갈린 실제 사례입니다.',
    4: '관찰 데이터를 보면, 사후에 AI인 줄 알게 된 경우 부정 반응이 56퍼센트였던 반면, 전면 표기 곡은 14퍼센트에 그쳤습니다. 특히 부정 반응의 69퍼센트가 음질이 아니라 인간 영역 침범과 기만감 때문이었습니다. 다만 댓글에는 조용한 보통 청취자가 빠져 있다는 편향도 짚고 넘어가야 합니다.',
    5: '관찰 데이터는 교란변수 때문에 상관관계까지만 말할 수 있습니다. 보컬로이드 곡들은 장르와 팬덤, 곡 완성도가 모두 달랐기 때문입니다. 그래서 진짜 병목이 기대 불일치인지 인과적으로 검증하기 위해 A/B 테스트를 설계했습니다.',
    6: '두 그룹 모두 동일한 30초 AI 인디 팝 음원 한 곡을 들었습니다. A그룹은 듣고 평가한 뒤 AI 곡이라고 고지했고, B그룹은 청취 전부터 버추얼 보컬 태그와 캐릭터 페르소나를 제시했습니다. 미청취와 중복 응답만 사전 제외하고, 평균 대치나 극단값 삭제는 하지 않기로 미리 규칙을 확정했습니다.',
    7: '블라인드 1차 평가 평균은 4.00점이었습니다. A그룹은 고지 후 2.35점으로 급락해 표준화 점수가 마이너스 1.92, 반면 B그룹은 3.90점으로 마이너스 0.12에 그쳐 기준선과 거의 같았습니다. 독립표본 t-검정 결과 p가 0.001보다 작아, 사전 페르소나 배치의 인과 효과가 확인됐습니다.',
    8: '분포를 보면 더 명확합니다. A그룹은 1~2점 거부층이 60퍼센트, B그룹은 4~5점 호감층이 70퍼센트로 반대 모양입니다. 두 집단을 합치면 평균 3.13점이라는 착시가 생기므로 집단 분리가 필수이고, 감점자 15명 중 11명이 속은 기분을 지목했습니다.',
    9: '이 분석의 한계는 표본이 40명으로 작고, 30초 단기 청취 기준이라 장기 시청 지속시간은 반영되지 않았다는 점입니다. 대신 결측치 평균 대치 없음, 실제 극단값 유지, 차트 점검 4문을 통과했다는 검증 로그를 남겨 신뢰도를 확보했습니다.',
    10: '결론은 하나입니다. AI를 인간처럼 숨기지 말고, 독립된 버추얼 AI 아티스트 태그와 페르소나를 전면에 배치하라는 것입니다. 채널 제목에 태그를 고정하고, 썸네일은 고유 캐릭터 아트워크로, 소개란에는 버추얼 세계관과 AI 활용 사실을 투명하게 공개하면 초기 악플과 이탈을 줄일 수 있습니다. 감사합니다.',
}


def build_slide1():
    s = new_slide()
    add_text(s, 0.35, 2.42, 12.633, 0.32,
             [{'runs': [('DATA LITERACY PROJECT', 11, True, BLUE)], 'align': PP_ALIGN.CENTER}])
    add_text(s, 0.35, 2.82, 12.633, 1.75,
             [{'runs': [('AI 음악의 거부감.\n기계음 때문일까, 기대 불일치 때문일까.', 36, True, INK)],
               'align': PP_ALIGN.CENTER, 'ls': 1.1}])
    add_text(s, 0.7, 4.85, 11.93, 0.4,
             [{'runs': [('유튜브 AI 음원 채널 브랜딩 의사결정을 위한 수집 설계와 인과 검증 A/B 테스트', 15, False, GRAY)],
               'align': PP_ALIGN.CENTER}])
    add_footer(s, 1)
    add_notes(s, NOTES[1])


def build_slide2():
    s = new_slide()
    add_eyebrow(s, '01 · 수집 설계와 조작적 정의')
    add_headline(s, '데이터를 모으기 전, 의사결정 질문과\n측정 기준부터 확정했다.')
    gw = 0.24
    cw = (11.933 - 3 * gw) / 4
    y, h = 2.0, 4.55
    cards = [
        ('질문', [
            ('b', '크리에이터가 AI 작곡 툴로 만든 음원을 유튜브 채널에 올릴 때, 초기 악플과 이탈을 줄이려면'),
            ('bl', '채널 제목 · 썸네일 · 아티스트 소개'),
            ('b', '를 어떻게 운영해야 할까?'),
        ]),
        ('조작적 정의', [
            ('b', '청취 반응과 거부감을 3대 지표로 측정'),
            ('b', '① 댓글 부정 비율 (%)'),
            ('b', '② 5점 척도 호감도 (점)'),
            ('b', '③ 재생목록 저장 의향 (%)'),
        ]),
        ('관측 단위 — Tidy 표', [
            ('b', '1단계 관찰 데이터'),
            ('b', '· 1행 = 댓글 1건'),
            ('g', '비정형 텍스트 → 정형 사유 분류'),
            ('b', '2단계 실험 데이터'),
            ('b', '· 1행 = 설문 응답자 1명'),
        ]),
        ('측정의 한계', [
            ('b', '30초 단기 청취 기준'),
            ('bl', '→ 실제 유튜브 장기 시청 지속시간은 포착하지 못함'),
            ('g', '조작적 정의가 빠뜨리는 한계를 사전에 명시'),
        ]),
    ]
    for i, (kicker, paras) in enumerate(cards):
        cx = 0.7 + i * (cw + gw)
        add_card(s, cx, y, cw, h)
        ps = [K(kicker, size=12.5)]
        for kind, txt in paras:
            if kind == 'b':
                ps.append(B(txt))
            elif kind == 'g':
                ps.append(G(txt))
            elif kind == 'bl':
                ps.append(BL(txt))
        card_text(s, cx, y, cw, h, ps)
    add_footer(s, 2)
    add_notes(s, NOTES[2])


def build_slide3():
    s = new_slide()
    add_eyebrow(s, '02 · 사전 현황 — 실제 보도 사례')
    add_headline(s, '인기가요 1위를 차지한 AI 곡, 무대 위는 침묵했고\n여론은 갈라졌다.')
    gw = 0.28
    cw = (11.933 - 2 * gw) / 3
    y, h = 2.0, 3.85
    cards = [
        ('채널A 자막뉴스 — 2026.11.30', [
            ('h', '멜론 1위 → SBS 인기가요 1위'),
            ('b', "AI 제작 곡 '꿈꾸던 어른이 되었나요' (머무르)"),
            ('g', '음원 차트 정상에 이어 음악방송 1위까지 기록'),
        ]),
        ('현장 장면', [
            ('h', '무대 위의 침묵'),
            ('b', '발표 직후, 무대 위 가수들이 말을 잇지 못하는 장면이 그대로 송출'),
        ]),
        ('여론의 반응', [
            ('h', '김재중의 SNS 비판'),
            ('b', '“오늘의 진짜 1위는 무대 위에 있었던 가수분들이었다”'),
            ('g', '“AI 성과 인정과 인간과 동등한 지위 부여는 다른 문제”'),
        ]),
    ]
    for i, (kicker, paras) in enumerate(cards):
        cx = 0.7 + i * (cw + gw)
        add_card(s, cx, y, cw, h)
        ps = [K(kicker, BLUE, 11)]
        for kind, txt in paras:
            if kind == 'h':
                ps.append({'runs': [(txt, 16, True, INK)], 'sa': 6})
            elif kind == 'b':
                ps.append(B(txt))
            elif kind == 'g':
                ps.append(G(txt))
        card_text(s, cx, y, cw, h, ps)
    add_card(s, 0.7, 6.05, 11.933, 0.7)
    add_text(s, 1.0, 6.05, 11.333, 0.7, [
        {'runs': [('출처 — ', 11, False, GRAY), ('채널A 자막뉴스 (2026.11.30)', 11, True, INK),
                  (' · 실재 영상: http://www.youtube.com/watch?v=cKBjfaLBHEY', 11, False, GRAY)]}],
        anchor=MSO_ANCHOR.MIDDLE)
    add_footer(s, 3)
    add_notes(s, NOTES[3])


def build_slide4():
    s = new_slide()
    add_eyebrow(s, '03 · 상관관계 분석과 병목 진단')
    add_headline(s, "부정 반응의 69%는 음질이 아닌\n'인간 영역 침범과 기만감'에서 발생한다.")
    cx, cy, cw, ch = 0.7, 2.0, 4.15, 4.75
    add_card(s, cx, cy, cw, ch)
    card_text(s, cx, cy, cw, ch, [
        {'runs': [('핵심 인사이트', 11, True, BLUE)], 'sa': 2},
        {'runs': [('69.0%', 44, True, BLUE)], 'sa': 2},
        {'runs': [('부정 반응 중 ‘인간 영역 침범·기만감’ 사유', 13, True, INK)], 'sa': 2},
        {'runs': [('(116건 / 168건 · 기계음·음질 어색함 20.8% · 기타 10.1%)', 10.5, False, GRAY)], 'sa': 14},
        {'runs': [('빠진 사람 점검 — 2주차', 11, True, INK)], 'sa': 2},
        {'runs': [('댓글은 감정이 격앙된 이용자 위주로 작성 → ‘보통이었던 조용한 청취자’가 누락되는 편향', 11, False, INK)], 'sa': 14},
        {'runs': [('상관 ≠ 인과 — 6주차', 11, True, INK)], 'sa': 2},
        {'runs': [('보컬로이드 곡 비교에는 장르·팬덤·곡 완성도(교란변수)가 혼재 — 상관관계만으로 인과를 단정할 수 없음', 11, False, INK)], 'sa': 0},
    ])
    s.shapes.add_picture(CHART1, Inches(5.1), Inches(2.56), width=Inches(7.53), height=Inches(3.63))
    add_footer(s, 4)
    add_notes(s, NOTES[4])


def build_slide5():
    s = new_slide()
    add_eyebrow(s, '04 · 병목 가설과 교란변수 통제')
    add_headline(s, '관찰 데이터의 편향과 교란변수를 걷어내기 위해\nA/B 테스트를 설계했다.')
    gw = 0.28
    cw = (11.933 - 2 * gw) / 3
    y, h = 2.0, 4.55
    cards = [
        ('① 진짜 병목 — 음질이 아니다', [
            ('b', '부정 반응의 69.0%가 ‘인간 영역 침범·기만감’'),
            ('g', '기계음·음질 어색함은 20.8%에 그침 (n=168)'),
            ('bl', '→ 거부감의 병목은 기대 불일치 (프레이밍)'),
        ]),
        ('② 상관관계의 한계', [
            ('b', '전면 표기 곡의 낮은 부정 반응(14.0%)은 관찰 상관'),
            ('g', '보컬로이드 비교에는 장르·팬덤·곡 완성도(교란변수) 혼재'),
            ('bl', '→ 상관만으로 인과 단정 불가'),
        ]),
        ('③ 해결 가설', [
            ('b', '독립 버추얼/AI 태그·페르소나를 전면 배치하면'),
            ('bl', '음원 본연의 호감도가 유지될 것'),
            ('g', '→ A/B 테스트로 인과 검증'),
        ]),
    ]
    for i, (kicker, paras) in enumerate(cards):
        cx = 0.7 + i * (cw + gw)
        add_card(s, cx, y, cw, h)
        ps = [K(kicker, size=12.5)]
        for kind, txt in paras:
            if kind == 'b':
                ps.append(B(txt))
            elif kind == 'g':
                ps.append(G(txt))
            elif kind == 'bl':
                ps.append(BL(txt))
        card_text(s, cx, y, cw, h, ps)
    add_footer(s, 5)
    add_notes(s, NOTES[5])


def build_slide6():
    s = new_slide()
    add_eyebrow(s, '05 · 실험 설계와 사전 정제 규칙')
    add_headline(s, '동일한 30초 AI 음원 1곡과 사전 확정된 정제 규칙으로\n프레이밍만 분리했다.')
    gw = 0.28
    cw = (11.933 - gw) / 2
    y, h = 2.0, 2.7
    top_cards = [
        ('통제변인 — 동일 조건', [
            ('bl', 'AI로 생성한 동일한 30초 인디 팝 음원 1곡'),
            ('g', '출처를 특정하지 않은 무작위 배정 설문조사'),
            ('b', '총 N=40 (A그룹 n=20 · B그룹 n=20)'),
        ]),
        ('조작변인 — 프레이밍만 분리', [
            ('b', 'A그룹 · 사후 고지 (n=20)'),
            ('g', '블라인드 청취 → 1차 평가 → “AI가 생성한 곡입니다” 고지 → 최종 평가'),
            ('b', 'B그룹 · 사전 페르소나 (n=20)'),
            ('g', '청취 전 [AI Virtual Vocal] 태그·독립 버추얼 캐릭터 페르소나 제시 → 최종 평가'),
        ]),
    ]
    for i, (kicker, paras) in enumerate(top_cards):
        cx = 0.7 + i * (cw + gw)
        add_card(s, cx, y, cw, h)
        ps = [K(kicker, size=12.5)]
        for kind, txt in paras:
            if kind == 'b':
                ps.append(B(txt))
            elif kind == 'g':
                ps.append(G(txt))
            elif kind == 'bl':
                ps.append(BL(txt))
        card_text(s, cx, y, cw, h, ps)
    by, bh = 4.95, 1.75
    add_card(s, 0.7, by, 11.933, bh)
    card_text(s, 0.7, by, 11.933, bh, [
        K('분석 전 사전 확정 정제 로그 — 3·5주차', size=11),
        B('① 30초 음원 미청취 · 중복 응답 행만 사전 제외', size=11),
        B('② 결측치 평균 대치 금지 — 편차 0인 가짜 값으로 표준편차가 줄어 “없는 차이”가 유의해 보이는 왜곡 방지', size=11),
        B('③ 소수 극단 점수(5점 1명 등)는 입력 오류가 아닌 실제 극단값 — 임의 삭제 없이 유지, 평균·중앙값 병기', size=11),
    ])
    add_footer(s, 6)
    add_notes(s, NOTES[6])


def build_slide7():
    s = new_slide()
    add_eyebrow(s, '06 · 기술통계와 표준화 검증')
    add_headline(s, '사전 페르소나 배치 시 평균 3.90점·중앙값 4.00점으로\n본연의 호감도를 지켰다.')
    cx, cy, cw, ch = 0.7, 2.0, 4.6, 4.75
    add_card(s, cx, cy, cw, ch)
    card_text(s, cx, cy, cw, ch, [
        {'runs': [('z-점수 표준화 기준', 11, True, BLUE)], 'sa': 2},
        {'runs': [(f'기준선 = 블라인드 1차 평가 (n=20 · 평균 {S["m_bl"]} · SD {S["sd_bl"]})', 10.5, False, GRAY)], 'sa': 10},
        {'runs': [('블라인드 1차', 11, True, INK), (f'   평균 {S["m_bl"]} · 중앙값 {S["md_bl"]} · SD {S["sd_bl"]} · n=20', 10.5, False, GRAY)], 'sa': 4},
        {'runs': [('A그룹 · 사후 고지', 11, True, INK), (f'   평균 {S["m_a"]} · 중앙값 {S["md_a"]} · SD {S["sd_a"]} · n=20', 10.5, False, GRAY)], 'sa': 2},
        {'runs': [(f'   z = {S["z_a"]}', 11, True, BLUE), (' — 기준선 대비 약 2칸 아래로 급락', 10.5, False, GRAY)], 'sa': 10},
        {'runs': [('B그룹 · 사전 페르소나', 11, True, INK), (f'   평균 {S["m_b"]} · 중앙값 {S["md_b"]} · SD {S["sd_b"]} · n=20', 10.5, False, GRAY)], 'sa': 2},
        {'runs': [(f'   z = {S["z_b"]}', 11, True, BLUE), (' — 기준선과 거의 같은 위치 유지', 10.5, False, GRAY)], 'sa': 10},
        {'runs': [('독립표본 t-검정 (양측)', 11, True, INK)], 'sa': 2},
        {'runs': [('A 최종 vs B 최종', 11, False, INK), (f'   {S["t_ab"]}', 11, True, BLUE), (' — 인과 효과 확인', 10.5, False, GRAY)], 'sa': 2},
        {'runs': [('블라인드 1차 vs B 최종', 11, False, INK), (f'   {S["t_bl"]}', 11, False, GRAY)], 'sa': 10},
        {'runs': [('평균·중앙값 병기 — 소수 극단값(5점 1명)은 삭제 없이 유지 · SD는 표본 표준편차(ddof=1)', 9.5, False, GRAY)], 'sa': 0},
    ])
    s.shapes.add_picture(CHART2, Inches(5.55), Inches(2.665), width=Inches(7.08), height=Inches(3.42))
    add_footer(s, 7)
    add_notes(s, NOTES[7])


def build_slide8():
    s = new_slide()
    add_eyebrow(s, '07 · 분포의 모양과 집단 분리')
    add_headline(s, '분포를 그리자 1~2점 거부층이 60%에서 10%로 급감한\n병목 해소가 확인되었다.')
    cx, cy, cw, ch = 0.7, 2.0, 4.15, 4.75
    add_card(s, cx, cy, cw, ch)
    card_text(s, cx, cy, cw, ch, [
        K('① 분포의 모양 — 오른쪽 꼬리', size=11),
        B(f'A그룹은 오른쪽 꼬리 분포 → 평균 {S["m_a"]} > 중앙값 {S["md_a"]}'),
        G('평균만 보면 0.35점 과대 해석 위험'),
        SP(10),
        K('② 집단 혼합의 착시 — 4주차', size=11),
        B('A+B 전체 평균 3.13점은 상반된 두 봉우리를 가림'),
        BL('→ 집단 분리와 분포 시각화 필수'),
        SP(10),
        K('③ 병목 해소 확인', size=11),
        B(f'1~2점 거부층 {S["pct_a_rej"]}%(12명) → {S["pct_b_rej"]}%(2명) 급감'),
        G('감점자 15명 중 11명(73.3%)이 ‘속은 기분·기대 불일치’ 선택'),
    ])
    s.shapes.add_picture(CHART3, Inches(5.1), Inches(2.56), width=Inches(7.53), height=Inches(3.63))
    add_footer(s, 8)
    add_notes(s, NOTES[8])


def build_slide9():
    s = new_slide()
    add_eyebrow(s, '08 · 데이터 한계와 검증 로그')
    add_headline(s, '분석의 신뢰도를 위해 측정 한계와 차트 점검 4문을\n투명하게 검증했다.')
    gw = 0.28
    cw = (11.933 - 2 * gw) / 3
    y, h = 2.0, 4.55
    cards = [
        ('① 표본·조작적 정의의 한계', [
            ('b', '설문 N=40 소규모 실험 (그룹별 n=20)'),
            ('b', '댓글 관찰 표본 n=600 — 시뮬레이션 데이터'),
            ('g', '30초 단기 청취 기준 → 장기 시청 지속시간 미포함'),
        ]),
        ('② 정제·이상치 투명성', [
            ('b', '결측치 평균 대치 없음'),
            ('b', '실제 극단값(5점 1명 등) 삭제 없이 유지'),
            ('b', '미청취·중복 행만 사전 제외'),
        ]),
        ('③ 정직한 차트 점검 4문', [
            ('b', '① 축 0에서 시작  ② 축 이름·단위 표기'),
            ('b', '③ 값 순 정렬 표기  ④ n·출처(시뮬레이션) 표기'),
            ('bl', '→ 파이·3D·이중 축·축 자르기 없음 — 4문 전부 통과'),
        ]),
    ]
    for i, (kicker, paras) in enumerate(cards):
        cx = 0.7 + i * (cw + gw)
        add_card(s, cx, y, cw, h)
        ps = [K(kicker, size=12.5)]
        for kind, txt in paras:
            if kind == 'b':
                ps.append(B(txt))
            elif kind == 'g':
                ps.append(G(txt))
            elif kind == 'bl':
                ps.append(BL(txt))
        card_text(s, cx, y, cw, h, ps)
    add_footer(s, 9)
    add_notes(s, NOTES[9])


def build_slide10():
    s = new_slide()
    add_eyebrow(s, '09 · 최종 의사결정 제언')
    add_headline(s, 'AI를 인간처럼 숨기지 말고 독립된 버추얼/AI 아티스트 태그와\n페르소나를 전면에 배치하라')
    gw = 0.28
    cw = (11.933 - 2 * gw) / 3
    y, h = 2.0, 4.55
    cards = [
        ('채널 제목 (Title)', [
            ('h', '[AI Virtual Vocal]'),
            ('b', '태그 고정 표기'),
            ('g', '기대 불일치의 원천을 제목 단계에서 차단'),
        ]),
        ('썸네일 (Thumbnail)', [
            ('b', '실사 가수 모방 대신'),
            ('bl', '고유 일러스트 · 버추얼 캐릭터 아트워크 전면 배치'),
            ('g', '실제 인물로 오인될 여지를 사전 제거'),
        ]),
        ('아티스트 소개 (Persona & Bio)', [
            ('b', '독립된 버추얼 세계관 프로필'),
            ('bl', 'AI 작곡 툴 활용 사실 투명 공개'),
            ('g', '창작 주체의 정체성을 투명하게 전달'),
        ]),
    ]
    for i, (kicker, paras) in enumerate(cards):
        cx = 0.7 + i * (cw + gw)
        add_card(s, cx, y, cw, h)
        ps = [K(kicker, size=12.5)]
        for kind, txt in paras:
            if kind == 'h':
                ps.append({'runs': [(txt, 17, True, BLUE)], 'sa': 4})
            elif kind == 'b':
                ps.append(B(txt))
            elif kind == 'g':
                ps.append(G(txt))
            elif kind == 'bl':
                ps.append(BL(txt))
        card_text(s, cx, y, cw, h, ps)
    add_footer(s, 10)
    add_notes(s, NOTES[10])


def main():
    make_chart1(CHART1)
    make_chart2(CHART2)
    make_chart3(CHART3)
    build_slide1()
    build_slide2()
    build_slide3()
    build_slide4()
    build_slide5()
    build_slide6()
    build_slide7()
    build_slide8()
    build_slide9()
    build_slide10()
    prs.save(PPTX)


if __name__ == '__main__':
    main()

    print('=== VERIFICATION ===')
    print(f'FONT = {FONT}')
    print(f'blind (n=20): mean={m_bl:.2f} median={md_bl:.2f} SD={sd_bl:.2f} | 4-5점 {fav_bl}명({S["pct_bl_fav"]}%) 1-2점 {rej_bl}명({S["pct_bl_rej"]}%)')
    print(f'A final (n=20): mean={m_a:.2f} median={md_a:.2f} SD={sd_a:.2f} | 4-5점 {fav_a}명({S["pct_a_fav"]}%) 1-2점 {rej_a}명({S["pct_a_rej"]}%)')
    print(f'B final (n=20): mean={m_b:.2f} median={md_b:.2f} SD={sd_b:.2f} | 4-5점 {fav_b}명({S["pct_b_fav"]}%) 1-2점 {rej_b}명({S["pct_b_rej"]}%)')
    print(f'z(A) = {z_a:.2f} | z(B) = {z_b:.2f}')
    print(f't(A vs B) = {t_ab:.2f}, {fmt_p(p_ab)}')
    print(f't(blind vs B) = {t_bl_b:.2f}, {fmt_p(p_bl_b)}')

    from PIL import Image
    for fn in (CHART1, CHART2, CHART3):
        im = Image.open(fn)
        print(f'{fn}: {im.size[0]}x{im.size[1]}px, dpi={im.info.get("dpi")}')
        assert im.info.get('dpi', (0, 0))[0] >= 299.9

    prs2 = Presentation(PPTX)
    n_slides = len(prs2.slides._sldIdLst)
    assert n_slides == 10
    notes_ok = True
    for i, sl in enumerate(prs2.slides, 1):
        txt = (sl.notes_slide.notes_text_frame.text or '').strip()
        print(f'slide {i:02d}: notes={len(txt)} chars')
        if not txt:
            notes_ok = False
    assert notes_ok
    print(f'slides={n_slides}/10, speaker_notes_all_nonempty={notes_ok}')

    all_text = []
    for sl in prs2.slides:
        for sh in sl.shapes:
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        all_text.append(r.text)
    joined = '\n'.join(all_text).replace('\x0b', '\n')
    required = ['69.0%', '14.0%', '20.8%', '10.1%', '2.35', '3.90', '4.00',
                '1.14', '0.86', '0.97', '73.3%', '3.13',
                f'z = {MINUS}1.92', f'z = {MINUS}0.12', 't = 4.64, p < 0.001',
                't = 0.35, p = 0.73', 'N=40', 'n=600', 'n=168', 'n=20',
                'cKBjfaLBHEY', 'AI를 인간처럼 숨기지 말고', '[AI Virtual Vocal]',
                'DATA LITERACY PROJECT']
    missing = [k for k in required if k not in joined]
    assert not missing, f'missing: {missing}'
    print(f'key_figures_in_slide_text: all {len(required)} present')

    assert abs(168 / 300 * 100 - 56.0) < 0.01 and abs(42 / 300 * 100 - 14.0) < 0.01
    assert abs(116 / 168 * 100 - 69.0) < 0.06 and abs(35 / 168 * 100 - 20.8) < 0.06
    assert abs(17 / 168 * 100 - 10.1) < 0.06
    print('chart1_label_consistency: 56.0% / 14.0% / 69.0% / 20.8% / 10.1% (n=300, n=168) OK')
    print('ALL CHECKS PASSED')
