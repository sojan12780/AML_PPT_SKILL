"""Version 2 example, every part editable: python example_native.py <output folder>
Topic: a mass on a spring. All numbers are calculated or simulated demo values."""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
from native import *
import numpy as np

O = Path(sys.argv[1])
O.mkdir(parents=True, exist_ok=True)
m_, k_, c_, g_ = 2.0, 800.0, 8.0, 9.81                       # kg, N/m, N s/m, m/s2
wn = (k_ / m_) ** .5
ze = c_ / 2 / (k_ * m_) ** .5
x0 = m_ * g_ / k_ * 1e3                                       # mm
rng = np.random.default_rng(0)


def spring(d, ox, oy, k, labels=True):
    """the main object of the talk: drawn once as a function, used on the cover, in the ring and on the slides"""
    m = Map(d, ox, oy, k)
    m.rect(-3, 4, 6, .5)
    pts = [(0, 4), (0, 3.6)] + [(.6 * (-1) ** i, 3.4 - i * .3) for i in range(8)] + [(0, 1), (0, .6)]
    for a, b in zip(pts, pts[1:]):
        m.line(a, b, B, 2)
    m.rect(-1.2, -1, 2.4, 1.6, 'DCE6F5', t='m' if labels else None, size=14)
    if labels:
        m.arrow((0, -1), (0, -2.6)); m.text('mg', .75, -2.2, 40, 14, RD)
        m.arrow((-2, 0), (-2, 1.8), PU); m.text('kx', -2.7, 1, 40, 14, PU)
        m.text('spring k', 1.75, 2.4, 80, 12, B)
    return m


d = Deck2('Editable example')
d.cover2(['Vibration of a Mass', 'on a Spring'], 'Example deck of version 2\n(all numbers calculated or simulated)', ['AML Laboratory, Tech University of Korea', 'Name', 'Date'], 'Title.', '안녕하십니까. 저는 한국공학대학교 AML 연구실의 이름입니다. 오늘은 용수철에 매달린 질량의 진동을 소개해 드리겠습니다.')
spring(d, 730, 215, 24)
d.contents2(['System', 'Equation', 'Results', 'Sensitivity', 'Limits', 'Plan'], 'Order of the talk.', '발표 순서입니다. 시스템, 수식, 결과, 민감도, 한계, 계획 순서로 말씀드리겠습니다.')
spring(d, 625, 285, 17, False)

d.new('01', 'The Answer in One Page', 'Where does the mass rest, and how fast does it move?', 'Up force equals down force.', '먼저 결론입니다. 용수철의 힘과 무게가 같은 곳에서 질량이 멈춥니다. 왼쪽은 힘을 그린 그림이고, 오른쪽은 두 힘의 크기입니다. 두 막대의 높이가 같습니다.', True)
spring(d, 240, 262, 30).group('Spring and mass')
d.eq('k x_{0} = m g', 345, 150, 145, 40, 20, frame=True)
d.cap('Forces on the mass (not to scale)', 33, 346, 460)
d.bar(520, 98, 400, 245, ['UP', 'DOWN'], [('spring', [k_ * x0 / 1e3, None], PU), ('weight', [None, m_ * g_], '404040')], 'Force (N)', 'The two forces are equal', (0, 25), 5, kind='s', fmt='0.0', gap=80)
d.cap('Calculated example: m = 2 kg, k = 800 N/m', 520, 346, 400)
d.ul([f'The mass rests at **x_{{0}} = {x0:.1f} mm**', f'It moves with **{wn / 2 / np.pi:.2f} Hz** after a push', 'The damping value is !!assumed!!'], 50, 385, 860, 80, 15, 6)

d.new('02', 'Equation of Motion', 'Three steps to the frequency', 'Three steps.', '수식을 세 단계로 구합니다. 첫째, 힘의 균형을 씁니다. 둘째, 질량으로 나눕니다. 셋째, 고유 진동수를 얻습니다.', True)
d.derive([('1  Forces', 'Mass times acceleration\nis the sum of the forces', r'm\ddot{x} + c\dot{x} + k x = F(t)', '1'),
          ('2  Divide by m', 'Two numbers are left:\nω_{n} and ζ', r'\ddot{x} + 2\zeta\omega_n\dot{x} + \omega_n^2 x = \frac{F(t)}{m}', '2'),
          ('3  Result', 'Stiffer or lighter\nmeans faster', r'\omega_n = \sqrt{\frac{k}{m}}, \qquad \zeta = \frac{c}{2\sqrt{k m}}', '3')])
d.key(f'ω_{{n}} = {wn:.0f} rad/s, ζ = {ze:.2f}', 280, 345, 400)
d.ul(['The frequency depends on **k/m**, not on the push', 'With ζ below 1 the mass swings, with ζ above 1 it creeps back'], 50, 410, 860, 60, 14.5, 6)

d.new('03', 'Results', 'Movement after a push, and response to a shaker', 'Two charts.', '왼쪽 그래프는 시간에 따른 움직임입니다. 점은 모의 측정값이고, 선은 계산값입니다. 오른쪽은 주파수에 따른 크기입니다. 고유 진동수에서 가장 큽니다. 초록색 점선은 허용 한계입니다.', True)
t = np.linspace(0, 1, 160)
wd = wn * (1 - ze ** 2) ** .5
y = lambda t: 5 * np.exp(-ze * wn * t) * np.cos(wd * t)
ts = t[::6]
d.xy(33, 98, 440, 290, [('calculated', t, y(t), B, '- 2.25'), ('simulated sensor', ts, y(ts) + rng.normal(0, .25, len(ts)), OR, 'o 6')] + d.limit(-1, 1, 0, 1, 'limit ±1 mm'), 'Time (s)', 'Movement x (mm)', '(a) After a push of 5 mm', (0, 1), (-6, 6), .2, 2, yf='0', xf='0.0')
r = np.logspace(-1, 1, 120)
H = 1 / np.sqrt((1 - r ** 2) ** 2 + (2 * ze * r) ** 2)
d.xy(487, 98, 440, 290, [('calculated', r, H, B, '- 2.25'), ('#peak', [1], [1 / 2 / ze], '000000', 's 7')], 'Frequency / ω_{n}', 'Amplification', '(b) Response to a shaker (square: peak)', (.1, 10), (0, 6), None, 1, log=True)
d.cap('Calculated; the sensor points are simulated', 33, 390, 894)
d.ul(['The movement is below 1 mm after about **0.8 s**', f'At ω_{{n}} a small shaking force becomes !!{1 / 2 / ze:.0f} times!! larger'], 50, 418, 860, 60, 14.5, 6)

d.new('04', 'Sensitivity', 'Which input matters most?', 'Stiffness and mass matter most.', '이 그림은 입력값이 십 퍼센트 변할 때 진동수가 얼마나 변하는지 보여 줍니다. 파란색은 감소, 주황색은 증가입니다. 오른쪽 표는 같은 값입니다.')
f = lambda k=1, m=1, c=1: (wn * (k / m) ** .5 * (1 - (ze * c / (k * m) ** .5) ** 2) ** .5 / wd - 1) * 100
rows = [('Stiffness k', f(k=.9), f(k=1.1)), ('Mass m', f(m=.9), f(m=1.1)), ('Damping c', f(c=.9), f(c=1.1))]
d.bar(33, 98, 470, 290, [q[0] for q in rows], [('input −10 %', [q[1] for q in rows], B), ('input +10 %', [q[2] for q in rows], OR)], '', 'Change of the frequency in %', (-8, 8), 2, kind='h', fmt='+0.0;−0.0;0.0')
d.cap('One input changed at a time (calculated)', 33, 390, 470)
d.head('What this means', 530, 104, 397, GREEN)
d.nums(['Measure **stiffness and mass** first', 'Damping changes the height of the peak, but hardly the frequency', 'A heavier mass makes the system **slower**'], 540, 148, 380, 52)
d.tab(530, 316, 397, [('Input', 2), ('−10 %', 1), ('+10 %', 1)], [[a] + [f'{v:+.1f} %'.replace('-', '−') for v in (b, c)] for a, b, c in rows], rh=26, size=12.5)
d.ul(['Read the longest bar first: this input needs the best measurement'], 50, 440, 860, 30, 14.5)

d.new('05', 'Limitations', 'What this example does not show', 'Limits.', '이 예제의 한계와 해결 방법입니다.')
d.stairs([('① Simulated sensor data', 'Repeat with a real sensor'), ('② Damping is assumed', 'Measure the decay')])
d.new('06', 'Future Plan', 'Road map', 'Road map.', '마지막으로 앞으로의 계획입니다. 측정, 비교, 개선 순서로 진행하겠습니다.', True)
d.timeline([('Now', ['Model finished']), ('Next', ['Real sensor', 'Damping test']), ('Later', ['Compare', 'Improve'])], y=280)
d.cap('Research road map', 33, 400, 894)
d.end('한국공학대학교 AML 연구실  이름', 'Thanks.', '이상으로 발표를 마치겠습니다. 감사합니다.')
d.new('A', 'Appendix: Formula Sheet', 'All formulas on one page', 'Formulas.', '부록입니다. 사용한 수식을 한 장에 모았습니다. 질문이 있을 때 사용하겠습니다.')
d.formulas([('Balance', 'k x_0 = m g'), ('Natural frequency', r'\omega_n = \sqrt{k/m}'), ('Damping ratio', r'\zeta = \frac{c}{2\sqrt{km}}', 14), ('Damped frequency', r'\omega_d = \omega_n\sqrt{1-\zeta^2}'), ('Free movement', r'x = x_i e^{-\zeta\omega_n t}\cos\omega_d t'), ('Peak', r'H_{max} \approx \frac{1}{2\zeta}', 14)])
d.save(O / 'example_native.pptx', readings=[('ω_n', '오메가 엔'), ('ζ', '제타')], qa=[('측정값입니까?', '아닙니다. 모의 데이터입니다.')], title='발표 대본: 예시', who='한국공학대학교 AML 연구실  이름')
