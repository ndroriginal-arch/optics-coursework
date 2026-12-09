# -*- coding: utf-8 -*-
"""Параксиальный расчёт склеенного дуплета (вариант № 10): пункты 1-3 курсовой -> calc/results.json.

Методика - учебник О.А. Евтихиевой «Геометрическая оптика» (МЭИ, 2021):
  первый/второй параксиальный луч - § 3.4, (3.13), (3.14), с. 24-25; правило знаков - § 1.3, с. 6-7;
  матрицы T, R, M - § 4.1, с. 29-31; кардинальные элементы - § 4.3, с. 34;
  апертурная диафрагма матричным методом - § 5.2, (5.1), с. 41-43; зрачки - с. 43-45; увеличения в зрачках - с. 40.
Пункты 1-2 пересчитываются для сверки с документом пользователя (аудит), пункт 3 - основной результат.

python calc/optics.py            -> calc/results.json и краткая сводка в stdout
"""
import json
import math
import os

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'results.json')

# --- Исходные данные (задание, вариант № 10) ---
R_ = [18.5, -16.2, -106.0]            # радиусы, мм
D_ = [2.5, 1.5]                       # толщины, мм
N_ = [1.0, 1.651133, 1.805180, 1.0]   # n1..n4
D_SV = 7.2                            # световой диаметр, мм (допущение: у оправ всех трёх поверхностей)
Y1 = 10.0                             # высота предмета, мм
S1 = -45.0                            # положение предмета, мм
H1 = 10.0                             # высота первого луча в п. 1 и п. 2, мм


# --- Матрицы 2x2 (списки), учебник с. 30-31 ---
def mul(*ms):
    r = [[1.0, 0.0], [0.0, 1.0]]
    for m in ms:
        r = [[r[0][0] * m[0][0] + r[0][1] * m[1][0], r[0][0] * m[0][1] + r[0][1] * m[1][1]],
             [r[1][0] * m[0][0] + r[1][1] * m[1][0], r[1][0] * m[0][1] + r[1][1] * m[1][1]]]
    return r


def det(m):
    return m[0][0] * m[1][1] - m[0][1] * m[1][0]


def Rm(k, r=R_, n=N_):
    """Матрица преломления k-й поверхности (k = 0, 1, 2): [[1, 0], [(n_k - n_{k+1})/r_k, 1]] (с. 31)."""
    return [[1.0, 0.0], [(n[k] - n[k + 1]) / r[k], 1.0]]


def Tm(k, d=D_, n=N_):
    """Матрица перемещения после k-й поверхности: [[1, d_k/n_{k+1}], [0, 1]] (с. 30)."""
    return [[1.0, d[k] / n[k + 1]], [0.0, 1.0]]


def T_air(x):
    return [[1.0, x], [0.0, 1.0]]


# --- Параксиальный луч по (3.13)/(3.14): n'a' - n a = (n' - n) h / r;  h_{k+1} = h_k - a_{k+1} d_k ---
def trace(h1, a1, r=R_, d=D_, n=N_):
    """Ход первого (h, α) или второго (H, β) параксиального луча; строки - как в таблицах 1-3, 5 курсовой."""
    rows = []
    h, an = h1, a1 * n[0]
    for k in range(len(r)):
        dn = n[k + 1] - n[k]
        dn_r = dn / r[k]
        d_an = h * dn_r
        an = an + d_an
        a = an / n[k + 1]
        row = {'r': r[k], 'n': n[k + 1], 'dn': dn, 'dn_r': dn_r, 'd_an': d_an, 'an': an, 'a': a, 'h': h}
        if k < len(d):
            row['d'] = d[k]
            row['ad'] = a * d[k]
        rows.append(row)
        if k < len(d):
            h = h - a * d[k]
    return {'h1': h1, 'a1': a1, 'n1': n[0], 'rows': rows, 'h_last': rows[-1]['h'], 'a_last': rows[-1]['a']}


def main():
    res = {'input': {'r': R_, 'd': D_, 'n': N_, 'D_sv': D_SV, 'y1': Y1, 'S1': S1, 'h1': H1}}

    # ===== Пункт 1: кардинальные элементы =====
    fwd = trace(H1, 0.0)
    f_ = H1 / fwd['a_last']
    SFp = fwd['h_last'] / fwd['a_last']
    rr, dr, nr = [-x for x in R_[::-1]], D_[::-1], N_[::-1]
    rev = trace(H1, 0.0, rr, dr, nr)
    f_rev = H1 / rev['a_last']
    SF = -rev['h_last'] / rev['a_last']
    norm = trace(f_, 0.0)
    R1, R2, R3, T1, T2 = Rm(0), Rm(1), Rm(2), Tm(0), Tm(1)
    M = mul(R3, T2, R2, T1, R1)
    A, B, C, Dd = M[0][0], M[0][1], M[1][0], M[1][1]
    p1 = {
        'forward': fwd, 'reverse': rev, 'normalization': norm,
        'reverse_input': {'r': rr, 'd': dr, 'n': nr},
        'ray': {'f_prime': f_, 'SF_prime': SFp, 'SH_prime': SFp - f_, 'f': -f_rev, 'SF': SF, 'SH': SF - (-f_rev)},
        'R1': R1, 'R2': R2, 'R3': R3, 'T1': T1, 'T2': T2, 'M': M, 'detM': det(M),
        'matrix': {'f_prime': -N_[3] / C, 'SF_prime': -A * N_[3] / C, 'SH_prime': (1 - A) * N_[3] / C,
                   'f': N_[0] / C, 'SF': Dd * N_[0] / C, 'SH': (Dd - 1) * N_[0] / C},
        # узловые точки (с. 18): угловое увеличение 1 при z = f', z' = f; в воздухе совпадают с главными
        'nodal': {'SN': SF + f_, 'SN_prime': SFp + (-f_rev)},
    }
    res['p1'] = p1

    # ===== Пункт 2: положение и размер изображения =====
    a1 = H1 / S1
    obj = trace(H1, a1)
    Sp = obj['h_last'] / obj['a_last']
    beta = N_[0] * a1 / (N_[3] * obj['a_last'])
    MT0 = mul(M, T_air(-S1 / N_[0]))
    Sp_m = -MT0[0][1] / MT0[1][1]
    Mop = mul(T_air(Sp_m / N_[3]), MT0)
    res['p2'] = {'alpha1': a1, 'ray': obj, 'S_prime': Sp, 'beta': beta, 'y_prime': beta * Y1,
                 'MT0': MT0, 'S_prime_matrix': Sp_m, 'M_op': Mop, 'beta_matrix': Mop[0][0], 'det_Mop': det(Mop)}

    # ===== Пункт 3: апертурная диафрагма, входной и выходной зрачки =====
    Rdist = -S1                                       # ОП1 в вершине 1-й поверхности, R = -S1 (с. 42, рис. 5.6)
    Ls = {1: [[1.0, 0.0], [0.0, 1.0]], 2: mul(T1, R1), 3: mul(T2, R2, T1, R1)}
    diaph = []
    for i in (1, 2, 3):
        L = Ls[i]
        lr = L[0][0] * Rdist + L[0][1]
        amax = D_SV / (2.0 * lr)                     # (5.1), с. 43
        diaph.append({'i': i, 'D': D_SV, 'L': L, 'LR': lr, 'alpha_max': amax,
                      'alpha_max_deg': math.degrees(math.atan(amax))})
    ad = min(diaph, key=lambda x: x['alpha_max'])
    ad_i = ad['i']
    S_AD = [0.0, D_[0], D_[0] + D_[1]][ad_i - 1]     # от вершины 1-й поверхности

    # Проверка по первому лучу из осевой точки (таблица 5): (α1max)_i = |α1| * (D_i/2) / h_i
    h_obj = [row['h'] for row in obj['rows']]
    check1 = [{'i': i + 1, 'h': h_obj[i], 'kappa': (D_SV / 2) / h_obj[i],
               'alpha_max': abs(a1) * (D_SV / 2) / h_obj[i], 'LR_from_h': h_obj[i] / abs(a1)} for i in range(3)]

    # Входной зрачок (с. 44): Ls * [[1, P], [0, 1]], B = L11 P + L12 = 0
    Lsd = Ls[ad_i]
    P = -Lsd[0][1] / Lsd[0][0]
    beta_op1 = Lsd[0][0]                              # A = L11 = D_АД / D (с. 40, 44)
    D_in = D_SV / beta_op1
    S_P = -P                                          # P - от входного зрачка до ОП1 (рис. 5.7); S_P - от 1-й поверхности

    # Выходной зрачок (с. 44-45): [[1, P'], [0, 1]] * Qs, B = Q12 + P' Q22 = 0
    Qs = {1: M, 2: mul(R3, T2, R2), 3: R3}[ad_i]      # часть системы от АД до последней поверхности
    Pp = -Qs[0][1] / Qs[1][1]
    Mzr = mul(T_air(Pp / N_[3]), Qs)
    beta_op2 = Mzr[0][0]                              # = 1/Q22 при det Qs = 1
    D_out = beta_op2 * D_SV
    Qs_noR1 = mul(R3, T2, R2, T1)                     # для пояснения: Q12, Q22 у M и у R3T2R2T1 совпадают

    # Лучевая ветвь - независимо от матричной: АД - по первому лучу (таблица 8). Расчётный способ, случай «А» (с. 45):
    # АД перед всеми элементами - входной зрачок совпадает с ней (S_P = S_АД, D = D_АД)
    ad_ray = min(check1, key=lambda c: c['alpha_max'])['i']
    if ad_ray != 1:
        raise SystemExit('лучевая ветвь написана для случая «А» (АД - оправа 1-й поверхности)')
    S_P_ray, D_in_ray = 0.0, D_SV
    # Второй параксиальный луч (с. 24-25, (3.14); с. 45, случай «А»): H1 = 0 (центр АД = вершина 1-й пов.),
    # β1 = -y1/S1 - главный луч из точки B предмета (знак - § 1.3, с. 7)
    b1 = -Y1 / S1
    sec = trace(0.0, b1)
    Spp = sec['h_last'] / sec['a_last']               # β' = H / S'_P'  (с. 25)
    beta_op = N_[0] * b1 / (N_[3] * sec['a_last'])    # Лагранж-Гельмгольц (2.8) для плоскостей зрачков
    D_out2 = beta_op * D_in_ray
    y_img = sec['h_last'] - sec['a_last'] * Sp        # высота главного луча в плоскости изображения (контроль с п. 2)

    # Апертурные углы (с. 36, 40): 2 tg σA = |D / (S_P - S1)|, 2 tg σ'A = |D' / (S' - S'_P')|; γ0 tg σA = tg σ'A
    tgA = D_in / (2 * abs(S_P - S1))
    tgAp = D_out / (2 * abs(Sp - Pp))
    gamma0 = 1.0 / beta                               # (2.12) в воздухе: γ0 β0 = -f/f' = 1

    # Справка (вне задания): лучи из внеосевой точки B через края АД - высоты на поверхностях (виньетирование, § 5.4)
    def ray_B(yad):
        """Луч из точки B через точку АД на высоте yad: высоты на трёх поверхностях (без учёта отсечения)."""
        return [row['h'] for row in trace(yad, -(yad - Y1) / (0.0 - S1))['rows']]   # α = -dy/dx (с. 7)

    vign = []
    for edge in (D_SV / 2, -D_SV / 2):
        hs = ray_B(edge)
        out = [k + 1 for k, hv in enumerate(hs) if abs(hv) > D_SV / 2 + 1e-12]
        # луч задерживается первой оправой, за которую выходит; дальше его нет
        vign.append({'edge': edge, 'h': hs, 'stopped_by': out[0] if out else None})
    # граница: ниже какой высоты на АД лучи из B задерживает оправа k (|h_k| = D/2), бисекция
    limits = {}
    for k in (2, 3):
        lo, hi = -D_SV / 2, 0.0
        if abs(ray_B(lo)[k - 1]) <= D_SV / 2:
            limits[k] = None
            continue
        for _ in range(100):
            mid = (lo + hi) / 2
            lo, hi = (mid, hi) if abs(ray_B(mid)[k - 1]) > D_SV / 2 else (lo, mid)
        limits[k] = hi
    y_ex = -3.2                                       # пример: проходит 2-ю оправу, задерживается 3-й
    vign_info = {'edges': vign, 'limits': limits, 'example': {'y_AD': y_ex, 'h': ray_B(y_ex)}}

    res['p3'] = {
        'vignetting_B': vign_info,
        'R': Rdist, 'diaphragms': diaph, 'ad_index': ad_i, 'S_AD': S_AD, 'D_AD': D_SV,
        'check_first_ray': check1,
        'entrance': {'Ls': Lsd, 'P': P, 'S_P': S_P, 'beta_op1': beta_op1, 'D': D_in},
        'exit': {'Qs': Qs, 'Qs_noR1': Qs_noR1, 'P_prime': Pp, 'S_P_prime': Pp, 'M_zr': Mzr, 'det_M_zr': det(Mzr),
                 'beta_op2': beta_op2, 'inv_Q22': 1.0 / Qs[1][1], 'D_prime': D_out,
                 'from_first_surface': D_[0] + D_[1] + Pp, 'beta_op': beta_op1 * beta_op2},
        'second_ray': {'ad_index': ad_ray, 'S_AD': 0.0, 'D_AD': D_SV, 'S_P': S_P_ray, 'D': D_in_ray,
                       'beta1': b1, 'ray': sec, 'S_P_prime': Spp, 'beta_op': beta_op, 'D_prime': D_out2,
                       'y_image': y_img},
        'angles': {'tg_sigma_A': tgA, 'sigma_A_deg': math.degrees(math.atan(tgA)),
                   'tg_sigma_A_prime': tgAp, 'sigma_A_prime_deg': math.degrees(math.atan(tgAp)),
                   'gamma0': gamma0, 'gamma0_tgA': abs(gamma0) * tgA, 'ratio': tgA / tgAp},
    }

    # --- Самопроверки (расхождение методов = ошибка) ---
    p3 = res['p3']
    checks = {
        'p1_f': abs(p1['ray']['f_prime'] - p1['matrix']['f_prime']),
        'p1_SF': abs(p1['ray']['SF'] - p1['matrix']['SF']),
        'p1_SH': abs(p1['ray']['SH'] - p1['matrix']['SH']),
        'p1_detM': abs(p1['detM'] - 1),
        'p1_norm_alpha': abs(norm['a_last'] - 1),
        'p2_Sp': abs(Sp - Sp_m), 'p2_beta': abs(beta - Mop[0][0]),
        'p3_exit_S': abs(Pp - Spp), 'p3_beta_op': abs(beta_op1 * beta_op2 - beta_op),
        'p3_D_prime': abs(D_out - D_out2), 'p3_det_Mzr': abs(det(Mzr) - 1),
        'p3_inv_Q22': abs(beta_op2 - 1 / Qs[1][1]), 'p3_y_image': abs(y_img - beta * Y1),
        'p3_check1': max(abs(c['alpha_max'] - d['alpha_max']) for c, d in zip(check1, diaph)),
        'p3_angles': abs(abs(gamma0) * tgA - tgAp),
        'p3_noR1_same': abs(Qs_noR1[0][1] - M[0][1]) + abs(Qs_noR1[1][1] - M[1][1]),
        'p3_ad_same': float(ad_ray != ad_i), 'p3_S_P': abs(S_P_ray - S_P), 'p3_D': abs(D_in_ray - D_in),
        'p1_nodal': abs(p1['nodal']['SN'] - p1['ray']['SH']) + abs(p1['nodal']['SN_prime'] - p1['ray']['SH_prime']),
    }
    res['checks'] = checks
    bad = {k: v for k, v in checks.items() if v > 1e-9}
    res['checks_ok'] = not bad

    # писать, только если содержимое изменилось: время файла - признак свежести документа (tools/check_all.py)
    text = json.dumps(res, ensure_ascii=False, indent=1)
    old = open(OUT, encoding='utf-8').read() if os.path.exists(OUT) else None
    if text != old:
        with open(OUT, 'w', encoding='utf-8') as f:
            f.write(text)

    print(f"p1: f'={p1['ray']['f_prime']:.6f} S'F'={SFp:.6f} S'H'={SFp - f_:.6f} f={-f_rev:.6f} SF={SF:.6f} "
          f"SH={SF + f_rev:.6f} det={det(M):.9f}")
    print(f"p2: S'={Sp:.6f} beta={beta:.6f} y'={beta * Y1:.6f}")
    print('p3: alpha_max =', [round(d['alpha_max'], 6) for d in diaph], '-> АД: оправа', ad_i, 'поверхности')
    print(f"p3: S_P={S_P:.6f} D={D_in:.6f}  S'P'={Pp:.6f} (луч {Spp:.6f}) beta_op={beta_op:.6f} D'={D_out:.6f} "
          f"y(S')={y_img:.6f}")
    print(f"p3: tgσA={tgA:.6f} ({math.degrees(math.atan(tgA)):.3f}°) tgσ'A={tgAp:.6f} "
          f"({math.degrees(math.atan(tgAp)):.3f}°)")
    print('checks:', 'OK' if not bad else bad)
    return 0 if not bad else 1


if __name__ == '__main__':
    raise SystemExit(main())
