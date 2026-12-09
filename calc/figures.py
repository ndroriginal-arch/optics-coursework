# -*- coding: utf-8 -*-
"""Рисунки пункта 3 (7-10) в стиле рисунков пунктов 1-2: чёрные линии, Times/STIX, 200 dpi, ширина 6,5 дюйма.

Числа - из calc/results.json (python calc/optics.py). Результат - figures/fig07.png ... fig10.png.
  Рисунок 7  - определение апертурной диафрагмы матричным методом (масштаб условный; по рис. 5.6 учебника, с. 42)
  Рисунок 8  - входной и выходной зрачки матричным методом (по рис. 5.7 учебника, с. 44; дуплет в масштабе)
  Рисунок 9  - ход второго параксиального луча и выходной зрачок (по рис. 3.4 учебника, с. 24; в масштабе)
  Рисунок 10 - апертурные лучи из A и главный луч из B через всю систему (по вертикали масштаб увеличен в 2 раза)
В параксиальном приближении лучи преломляются в плоскостях вершин (учебник, с. 25); оправы показаны у края поверхностей.
"""
import json
import math
import os

import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import Arc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RES = json.load(open(os.path.join(ROOT, 'calc', 'results.json'), encoding='utf-8'))
OUT = os.path.join(ROOT, 'figures')
os.makedirs(OUT, exist_ok=True)

plt.rcParams.update({'font.family': 'Times New Roman', 'mathtext.fontset': 'stix', 'font.size': 13,
                     'axes.linewidth': 0, 'savefig.dpi': 200})
LW = 1.4
LW_RAY = 1.2
AXIS = dict(color='k', lw=0.9, ls=(0, (12, 3, 2, 3)))
PR = r'^{\prime}'                    # штрих, видимый в STIX

inp = RES['input']
p2, p3 = RES['p2'], RES['p3']
D_SV = inp['D_sv']
X_S = [0.0, inp['d'][0], inp['d'][0] + inp['d'][1]]
R_S = inp['r']


def new(w, h):
    fig, ax = plt.subplots(figsize=(w, h))
    ax.axis('off')
    return fig, ax


def save(fig, name):
    """PNG пишется, только если картинка изменилась: время файла - признак свежести документа (tools/check_all.py)."""
    import io
    p = os.path.join(OUT, name)
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=200, bbox_inches='tight', pad_inches=0.08, facecolor='white')
    plt.close(fig)
    data = buf.getvalue()
    if not os.path.exists(p) or open(p, 'rb').read() != data:
        with open(p, 'wb') as f:
            f.write(data)
    return p


def sag(k, y):
    r = R_S[k]
    return r - math.copysign(math.sqrt(r * r - y * y), r)


def draw_doublet(ax, h=D_SV / 2, lw=LW):
    ys = np.linspace(-h, h, 121)
    for k in range(3):
        ax.plot([X_S[k] + sag(k, y) for y in ys], ys, 'k', lw=lw)
    for s in (1, -1):
        ax.plot([X_S[0] + sag(0, h), X_S[2] + sag(2, h)], [s * h, s * h], 'k', lw=lw)


def mount(ax, x, h, ext=0.9, lw=2.2, dashed=False, tick=0.35):
    ls = (0, (3, 2)) if dashed else '-'
    for s in (1, -1):
        ax.plot([x, x], [s * h, s * (h + ext)], 'k', lw=lw, ls=ls)
        if tick:
            ax.plot([x - tick / 2, x + tick / 2], [s * h, s * h], 'k', lw=lw * 0.7)


def hdim(ax, x1, x2, y, text, dy=0.2, fs=13):
    ax.annotate('', xy=(x2, y), xytext=(x1, y), arrowprops=dict(arrowstyle='<|-|>', color='k', lw=0.8,
                                                                  shrinkA=0, shrinkB=0, mutation_scale=10))
    ax.text((x1 + x2) / 2, y + dy, text, ha='center', va='bottom', fontsize=fs)


def vdim(ax, x, y1, y2, text, tx, ty, ha='left', fs=13):
    ax.annotate('', xy=(x, y2), xytext=(x, y1), arrowprops=dict(arrowstyle='<|-|>', color='k', lw=0.8,
                                                                  shrinkA=0, shrinkB=0, mutation_scale=10))
    ax.text(tx, ty, text, ha=ha, va='center', fontsize=fs)


def line(ax, x1, y1, x2, y2, lw=0.5, ls='-'):
    ax.plot([x1, x2], [y1, y2], 'k', lw=lw, ls=ls)


# ------------------------------------------------------------------------------------------------------------------
def fig07():
    """АД матричным методом: три оправы, предельные лучи из A (масштаб условный, сходимость пучка преувеличена)."""
    fig, ax = new(6.5, 3.9)
    xA, xs = 0.0, [5.0, 6.6, 7.6]             # условные плоскости оправ (= вершин)
    hm = 1.0
    k = [1.0, 0.82, 0.74]                     # условное уменьшение высоты луча (реально 1; 0,980; 0,977 - табл. 5)
    ax.plot([-0.6, 11.6], [0, 0], **AXIS)
    # дуплет: условные дуги, вершины - в плоскостях оправ
    t = np.linspace(-1, 1, 81)
    for xv, b in zip(xs, (0.16, -0.14, -0.04)):
        ax.plot(xv + b * t * t, t * hm, 'k', lw=LW)
    for s in (1, -1):
        ax.plot([xs[0] + 0.16, xs[2] - 0.04], [s * hm, s * hm], 'k', lw=LW)
    for xv in xs:
        mount(ax, xv, hm, ext=0.42, lw=2.0, tick=0.16)
    # предельный луч оправы 1 (проходит), лучи оправ 2 и 3 (срезаются оправой 1)
    ax.plot([xA, xs[0], xs[1], xs[2], 11.3], [0, hm, hm * k[1], hm * k[2], hm * k[2] - 3.7 * 0.2], 'k', lw=LW_RAY)
    for kk in k[1:]:
        ax.plot([xA, xs[0]], [0, hm / kk], 'k', lw=0.9, ls=(0, (5, 3)))
        ax.plot(xs[0], hm / kk, 'kx', ms=6, mew=1.3)
    # дуги углов и подписи слева от оправы 1
    for kk, r0, lab in zip(k, (2.0, 2.9, 3.8), ('1', '2', '3')):
        ang = math.degrees(math.atan(hm / kk / (xs[0] - xA)))
        ax.add_patch(Arc((xA, 0), 2 * r0, 2 * r0, theta1=0, theta2=ang, color='k', lw=0.7))
        yy = r0 * math.sin(math.radians(ang)) + 0.05
        xx = r0 * math.cos(math.radians(ang))
        ax.text(xx - 0.05, yy + 0.12, rf'$(\alpha_{{1\max}})_{lab}$', fontsize=12, ha='right', va='bottom')
        line(ax, xx - 0.05, yy + 0.14, xx, yy - 0.02, lw=0.5)
    ax.plot(xA, 0, 'ko', ms=4)
    ax.text(xA - 0.12, -0.25, r'$A$', fontsize=14, ha='right')
    # подписи плоскостей
    ax.text(xs[0] + 0.12, 1.62, r'ОП$_1$', fontsize=12, ha='left')
    for i, xv in enumerate(xs):
        line(ax, xv, -1.42, xv, -1.95, lw=0.6)
        ax.text(xv, -2.22, rf'ОП$_{{({i + 1})}}$', fontsize=11, ha='center', va='top')
    vdim(ax, 10.3, -hm, hm, r'$D_i=D_{св}$', 10.45, 0.32)
    for s in (1, -1):
        line(ax, xs[2] + 0.12, s * hm, 10.45, s * hm, lw=0.5)
    hdim(ax, xA, xs[0], -1.85, r'$R=-S_1$', dy=0.06)
    line(ax, xA, -0.1, xA, -1.95, lw=0.6)
    ax.text(5.6, -2.95, r'ОП$_{(i)}$ - плоскость $i$-й оправы;  $\times$ - луч срезан оправой 1', fontsize=11,
            ha='center')
    ax.set_xlim(-0.8, 12.6)
    ax.set_ylim(-3.2, 2.0)
    return save(fig, 'fig07.png')


def fig08():
    """Зрачки матричным методом: дуплет в масштабе; АД = вх. зрачок у 1-й поверхности, вых. зрачок P'."""
    fig, ax = new(8.6, 6.4)
    ex = p3['exit']
    h, hp = D_SV / 2, ex['D_prime'] / 2
    xP, xPp = X_S[0], X_S[2] + ex['S_P_prime']
    ax.plot([-6.6, 10.6], [0, 0], **AXIS)
    draw_doublet(ax)
    mount(ax, X_S[0], h, ext=1.0, lw=2.6, tick=0)
    mount(ax, xPp, hp, ext=1.0, lw=1.5, dashed=True, tick=0.3)
    for xv, lab in ((X_S[0], r'ОП$_1$'), (X_S[2], r'ОП$_2$')):
        line(ax, xv, -7.9, xv, 5.3, lw=0.7)
        ax.text(xv, 5.45, lab, ha='center', va='bottom', fontsize=13)
    ax.text(-0.9, 6.5, 'АД = вх. зрачок', ha='right', va='center', fontsize=12)
    line(ax, -0.85, 6.4, X_S[0], h + 0.95)
    ax.text(xPp + 1.0, 6.5, 'вых. зрачок', ha='left', va='center', fontsize=12)
    line(ax, xPp + 0.95, 6.4, xPp, hp + 0.95)
    for xv in (xP, xPp):
        ax.plot(xv, 0, 'ko', ms=4)
    ax.text(xP - 0.2, -0.75, r'$P$', ha='right', fontsize=14)
    ax.text(xPp - 0.15, 0.35, rf'$P{PR}$', ha='right', fontsize=14)
    for xx, yy, nn in ((-4.8, 2.4, '1'), (1.2, -2.2, '2'), (3.25, -2.2, '3'), (9.4, 2.4, '4')):
        ax.text(xx, yy, rf'$n_{nn}$', ha='center', fontsize=13)
    vdim(ax, -2.6, -h, h, r'$D=D_{АД}$', -2.75, 0.55, ha='right')
    for s in (1, -1):
        line(ax, -2.75, s * h, X_S[0] - 0.1, s * h)
    vdim(ax, 7.3, -hp, hp, rf'$D{PR}$', 7.45, 0.55)
    for s in (1, -1):
        line(ax, xPp + 0.2, s * hp, 7.45, s * hp, ls=(0, (3, 2)))
    hdim(ax, X_S[2], xPp, -7.3, rf'$-S{PR}_{{P{PR}}}$', dy=0.12)
    line(ax, xPp, -hp - 1.0, xPp, -7.45)
    ax.annotate('', xy=(X_S[2], -5.7), xytext=(X_S[0], -5.7),
                arrowprops=dict(arrowstyle='-|>', color='k', lw=0.8, mutation_scale=10, shrinkA=0, shrinkB=0))
    ax.text(2.0, -5.55, r'$\mathbf{Q}_s=\mathbf{M}$', ha='center', va='bottom', fontsize=13)
    ax.text(X_S[0] - 0.3, -6.5, r'$\mathbf{L}_s=\mathbf{E}$', ha='right', va='center', fontsize=13)
    ax.set_xlim(-6.8, 10.8)
    ax.set_ylim(-8.0, 7.1)
    ax.set_aspect('equal')
    return save(fig, 'fig08.png')


def fig09():
    """Второй параксиальный луч (главный луч из B) через центр АД; продолжение назад даёт P'."""
    fig, ax = new(7.6, 4.9)
    sec = p3['second_ray']
    rows = sec['ray']['rows']
    b1, b3 = sec['beta1'], rows[-1]['a']
    Hs = [r_['h'] for r_ in rows]
    xPp = X_S[2] + sec['S_P_prime']
    ax.plot([-7.8, 11.2], [0, 0], **AXIS)
    draw_doublet(ax)
    mount(ax, X_S[0], D_SV / 2, ext=0.8, lw=2.4, tick=0)
    xl, xr = -7.3, 10.8
    pts = [(xl, Hs[0] - b1 * (xl - X_S[0]))] + [(X_S[k], Hs[k]) for k in range(3)] + [(xr, Hs[2] - b3 * (xr - X_S[2]))]
    ax.plot([p[0] for p in pts], [p[1] for p in pts], 'k', lw=LW_RAY + 0.2)
    for (xa, ya), (xb, yb) in ((pts[0], pts[1]), (pts[3], pts[4])):
        xm, ym = xa + 0.5 * (xb - xa), ya + 0.5 * (yb - ya)
        ax.annotate('', xy=(xm + 0.02 * (xb - xa), ym + 0.02 * (yb - ya)), xytext=(xm, ym),
                    arrowprops=dict(arrowstyle='-|>', color='k', lw=0.8, mutation_scale=13))
    xe = xPp - 0.9
    ax.plot([X_S[2], xe], [Hs[2], Hs[2] - b3 * (xe - X_S[2])], 'k', lw=0.9, ls=(0, (5, 3)))
    mount(ax, xPp, p3['exit']['D_prime'] / 2, ext=0.8, lw=1.4, dashed=True, tick=0.3)
    for xv in (X_S[0], xPp):
        ax.plot(xv, 0, 'ko', ms=4)
    ax.text(X_S[0] - 0.25, -0.62, r'$P$', ha='right', fontsize=14)
    ax.text(xPp - 0.1, 0.62, rf'$P{PR}$', ha='center', fontsize=14)
    r0 = 3.4
    ax.add_patch(Arc((X_S[0], 0), 2 * r0, 2 * r0, theta1=180 - math.degrees(math.atan(b1)), theta2=180, color='k', lw=0.8))
    ax.text(X_S[0] - r0 - 0.2, 0.42, r'$\beta_1$', ha='right', fontsize=14)
    r1 = 6.6
    ax.add_patch(Arc((xPp, 0), 2 * r1, 2 * r1, theta1=-math.degrees(math.atan(b3)), theta2=0, color='k', lw=0.8))
    ax.text(xPp + r1 + 0.2, -0.55, rf'$\beta{PR}_3$', ha='left', fontsize=14)
    # высоты H2, H3 (отрицательны: точки под осью)
    vdim(ax, X_S[1] + 0.05, 0, Hs[1], '', 0, 0)
    vdim(ax, X_S[2] + 0.1, 0, Hs[2], '', 0, 0)
    ax.text(X_S[1] - 0.6, -2.55, r'$-H_2$', ha='center', fontsize=12)
    line(ax, X_S[1] - 0.45, -2.1, X_S[1] + 0.03, Hs[1] / 2 - 0.05)
    ax.text(X_S[2] + 1.6, -2.4, r'$-H_3$', ha='center', fontsize=12)
    line(ax, X_S[2] + 1.35, -2.0, X_S[2] + 0.13, Hs[2] / 2)
    hdim(ax, X_S[2], xPp, -5.6, rf'$-S{PR}_{{P{PR}}}$', dy=0.12)
    line(ax, X_S[2], -D_SV / 2, X_S[2], -5.75)
    line(ax, xPp, -D_SV / 2 - 0.8, xPp, -5.75)
    ax.text(-7.2, 2.25, r'от точки $B$', fontsize=12, ha='left')
    for xx, yy, nn in ((-5.2, -1.2, '1'), (1.2, 2.2, '2'), (3.25, 2.2, '3'), (8.8, 1.0, '4')):
        ax.text(xx, yy, rf'$n_{nn}$', ha='center', fontsize=13)
    ax.set_xlim(-7.9, 11.4)
    ax.set_ylim(-6.3, 5.0)
    ax.set_aspect('equal')
    return save(fig, 'fig09.png')


def fig10():
    """Вся система: апертурные лучи из A, главный луч из B; масштаб по вертикали x2."""
    fig, ax = new(6.5, 4.1)
    Sp, yp = p2['S_prime'], p2['y_prime']
    S1, y1 = inp['S1'], inp['y1']
    n = inp['n']
    ky = 2.0
    XI = X_S[2] + Sp                                  # плоскость изображения: S' - от последней поверхности
    ax.plot([S1 - 4, XI + 6], [0, 0], **AXIS)

    def ray(yobj, hP, lw=LW_RAY):
        a = -(hP - yobj) / (0 - S1)
        h, an = hP, a * n[0]
        xs, ys = [S1], [yobj]
        for k in range(3):
            an += h * (n[k + 1] - n[k]) / R_S[k]
            a = an / n[k + 1]
            xs.append(X_S[k]); ys.append(h)
            if k < 2:
                h -= a * inp['d'][k]
        xs.append(XI); ys.append(h - a * (XI - X_S[2]))
        ax.plot(xs, [v * ky for v in ys], 'k', lw=lw)
        return xs, ys

    h = D_SV / 2
    for hP in (h, -h):
        _, ya = ray(0.0, hP)
        # самопроверка построения: апертурные лучи приходят в A' на оси, главный луч - в B' (y' из п. 2)
        assert abs(ya[-1]) < 1e-6, f'рисунок 10: апертурный луч пришёл на высоту {ya[-1]:.6f} вместо 0'
    cx, cy = ray(y1, 0.0, lw=LW_RAY + 0.5)
    assert abs(cy[-1] - yp) < 1e-6, f"рисунок 10: главный луч пришёл на высоту {cy[-1]:.6f} вместо y'={yp:.6f}"
    for k in range(3):
        line(ax, X_S[k], -h * ky, X_S[k], h * ky, lw=1.0)
    for s in (1, -1):
        line(ax, X_S[0], s * h * ky, X_S[2], s * h * ky, lw=1.0)
    mount(ax, X_S[0], h * ky, ext=3.2, lw=2.0, tick=0)
    ax.annotate('', xy=(S1, y1 * ky), xytext=(S1, 0), arrowprops=dict(arrowstyle='-|>', color='k', lw=1.4,
                                                                      mutation_scale=14, shrinkA=0, shrinkB=0))
    ax.annotate('', xy=(XI, yp * ky), xytext=(XI, 0), arrowprops=dict(arrowstyle='-|>', color='k', lw=1.4,
                                                                      mutation_scale=14, shrinkA=0, shrinkB=0))
    ax.text(S1 - 1.2, -2.8, r'$A$', ha='right', fontsize=14)
    ax.text(S1 - 1.2, y1 * ky, r'$B$', ha='right', va='center', fontsize=14)
    ax.text(XI + 1.3, 1.6, rf'$A{PR}$', ha='left', fontsize=14)
    ax.text(XI + 1.3, yp * ky, rf'$B{PR}$', ha='left', va='center', fontsize=14)
    ax.text(-12, 22.5, 'АД = вх. зрачок;\nвых. зрачок - рис. 8, 9', ha='center', va='bottom', fontsize=11)
    line(ax, -9, 22.0, X_S[0], h * ky + 3.2)
    xg = 45.0
    yg = (cy[-2] - (cy[-2] - cy[-1]) * (xg - X_S[2]) / (XI - X_S[2])) * ky
    ax.text(52, 6.0, 'главный луч', fontsize=11, ha='left')
    line(ax, 54, 5.6, xg, yg)
    ax.text(-33, -15.5, 'апертурные лучи', fontsize=11, ha='center')
    line(ax, -29, -13.2, -22.0, -h * ky * (-22.0 - S1) / (0 - S1))
    hdim(ax, S1, X_S[0], -45, r'$-S_1$', dy=0.8)
    hdim(ax, X_S[2], XI, -45, rf'$S{PR}$', dy=0.8)
    for xv, y0 in ((S1, -1), (X_S[0], -h * ky - 3.2), (X_S[2], -h * ky), (XI, yp * ky - 1)):
        line(ax, xv, y0, xv, -46)
    ax.set_xlim(S1 - 7, XI + 9)
    ax.set_ylim(-48, 30)
    ax.set_aspect(1)                                  # по вертикали ровно в ky = 2 раза крупнее
    return save(fig, 'fig10.png')


def main():
    for f in (fig07, fig08, fig09, fig10):
        print(os.path.relpath(f(), ROOT))


if __name__ == '__main__':
    main()
