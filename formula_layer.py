"""Excel 2013-compatible formulas for the workbook's calculation cells."""


def apply_formula_layer(wb):
    def put(sheet, cell, formula):
        wb[sheet][cell] = formula

    # Aggregate three panel inputs into triangular TOPSIS ratings.
    for r in range(3, 23):
        put('01a_Фаза1_Оценки', f'F{r}', f'=MIN(C{r}:E{r})')
        put('01a_Фаза1_Оценки', f'G{r}', f'=AVERAGE(C{r}:E{r})')
        put('01a_Фаза1_Оценки', f'H{r}', f'=MAX(C{r}:E{r})')

    ahp = wb['01b_Фаза1_Матрица']
    for cell, value in zip(('G2', 'H2', 'I2'),
                           ('Среднее геометрическое', 'Вес критерия AHP', 'Векторный вклад / вес')):
        ahp[cell] = value
    for r in range(3, 8):
        put('01b_Фаза1_Матрица', f'G{r}', f'=GEOMEAN(B{r}:F{r})')
        put('01b_Фаза1_Матрица', f'H{r}', f'=G{r}/SUM($G$3:$G$7)')
        contribution = '+'.join(f'{chr(ord("B") + j)}{r}*$H${3+j}' for j in range(5))
        put('01b_Фаза1_Матрица', f'I{r}', f'=({contribution})/H{r}')
    ahp['H8'] = 'Лямбда max'
    put('01b_Фаза1_Матрица', 'I8', '=AVERAGE(I3:I7)')
    ahp['H9'] = 'CR (RI=1.12)'
    put('01b_Фаза1_Матрица', 'I9', '=(I8-5)/(4*1.12)')

    # Group AHP alternative priorities from the three visible rating panels.
    concepts = [wb['01_Фаза1'].cell(r, 1).value for r in range(3, 7)]
    ahp['A10'] = 'Приоритеты альтернатив по критериям (коллективный AHP)'
    for col, value in enumerate(('Концепция', 'Ценность для владельца сайта', 'Реализуемость',
                                 'Доступность тестовых данных', 'Измеримость результата', 'Низкий риск'), 1):
        ahp.cell(11, col).value = value
    for ai, concept in enumerate(concepts):
        ahp.cell(12 + ai, 1).value = concept
        for cj in range(5):
            panel_terms, all_alternatives = [], []
            for panel_col in ('C', 'D', 'E'):
                own_row = 3 + ai * 5 + cj
                denominators = ','.join(f"'01a_Фаза1_Оценки'!{panel_col}{3 + other * 5 + cj}" for other in range(4))
                panel_terms.append(f"'01a_Фаза1_Оценки'!{panel_col}{own_row}/SUM({denominators})")
            numerator = f"GEOMEAN({','.join(panel_terms)})"
            for other in range(4):
                terms = []
                for panel_col in ('C', 'D', 'E'):
                    denominators = ','.join(f"'01a_Фаза1_Оценки'!{panel_col}{3 + k * 5 + cj}" for k in range(4))
                    terms.append(f"'01a_Фаза1_Оценки'!{panel_col}{3 + other * 5 + cj}/SUM({denominators})")
                all_alternatives.append(f"GEOMEAN({','.join(terms)})")
            col = chr(ord('B') + cj)
            put('01b_Фаза1_Матрица', f'{col}{12+ai}', f'={numerator}/SUM({",".join(all_alternatives)})')

    for r in range(9, 14):
        put('01_Фаза1', f'C{r}', f"='01b_Фаза1_Матрица'!H{r-6}")
    put('01_Фаза1', 'B14', "='01b_Фаза1_Матрица'!I9")
    for ai, r in enumerate(range(3, 7)):
        dp_terms, dn_terms = [], []
        for cj, weight_row in enumerate(range(9, 14)):
            tri_row = 3 + ai * 5 + cj
            upper_refs = ','.join(f"'01a_Фаза1_Оценки'!H{3 + k * 5 + cj}" for k in range(4))
            scale = f'MAX({upper_refs})'
            weight = f'$B${weight_row}'
            refs = [f"'01a_Фаза1_Оценки'!{col}{tri_row}" for col in ('F', 'G', 'H')]
            fuzzy = (f'({refs[0]}/{scale}*{weight}*0.9)',
                     f'({refs[1]}/{scale}*{weight})',
                     f'({refs[2]}/{scale}*{weight}*1.1)')
            dp_terms.append(f'(({fuzzy[0]}-1)^2+({fuzzy[1]}-1)^2+({fuzzy[2]}-1)^2)/3')
            dn_terms.append(f'({fuzzy[0]}^2+{fuzzy[1]}^2+{fuzzy[2]}^2)/3')
        dp = f"SQRT(SUM({','.join(dp_terms)}))"
        dn = f"SQRT(SUM({','.join(dn_terms)}))"
        put('01_Фаза1', f'G{r}', f'={dn}/({dp}+{dn})')
        terms = [f"'01b_Фаза1_Матрица'!{chr(ord('B') + cj)}{12+ai}*$C${9+cj}" for cj in range(5)]
        put('01_Фаза1', f'H{r}', '=' + '+'.join(terms))
    put('01_Фаза1', 'B15', '=INDEX(A3:A6,MATCH(MAX(G3:G6),G3:G6,0))')
    put('01_Фаза1', 'B16', '=INDEX(A3:A6,MATCH(MAX(H3:H6),H3:H6,0))')

    # Assignment costs and role totals; the selected assignment remains a solver decision.
    for r in range(3, 15):
        put('02_Фаза2', f'H{r}', f'=C{r}*(6-INDEX(D{r}:F{r},1,MATCH(LEFT(G{r},1),{{"A","B","C"}},0)))+0.3*(MATCH(LEFT(G{r},1),{{"A","B","C"}},0)-1)*C{r}')
    for r, role in zip(range(15, 18), 'ABC'):
        put('02_Фаза2', f'C{r}', f'=SUMIF($G$3:$G$14,"{role}*",$C$3:$C$14)')
    wb['02_Фаза2']['A18'] = 'Целевая функция: суммарная стоимость назначений'
    put('02_Фаза2', 'H18', '=SUM(H3:H14)')

    # COSMIC and UCP totals.
    for r in range(3, 15):
        put('03_Фаза3', f'H{r}', f'=SUM(D{r}:G{r})')
        put('03_Фаза3', f'I{r}', f'=IF(H{r}<=4,"Простой",IF(H{r}<=7,"Средний","Сложный"))')
        put('03_Фаза3', f'J{r}', f'=IF(I{r}="Простой",5,IF(I{r}="Средний",10,15))')
    for cell, formula in {
        'B15': '=SUM(H3:H14)', 'B17': '=SUM(J3:J14)',
        'B20': '=(B16+B17)*B18*B19', 'B21': '=B20*20',
        'B22': '=SUM(K3:K14)', 'B23': '=B21/B22',
    }.items():
        put('03_Фаза3', cell, formula)

    # Percentiles use the 1,000 simulation results displayed in the workbook.
    put('04_Фаза4', 'B3', '=ROUNDUP(PERCENTILE.INC(B37:B1036,0.8),0)')
    put('04_Фаза4', 'B4', '=ROUNDUP(PERCENTILE.INC(C37:C1036,0.8),0)')
    put('04_Фаза4', 'B5', '=ABS(B3-B4)')

    # Critical-path dates and CPM fields link to the task network and the resource schedule.
    ws = wb['05_Фаза5']
    id_to_row = {str(ws.cell(r, 1).value): r for r in range(3, 27)}
    predecessors, successors = {}, {r: [] for r in range(3, 27)}
    for r in range(3, 27):
        raw = str(ws.cell(r, 4).value or '')
        ids = [] if raw in ('', '—') else raw.split(',')
        predecessors[r] = [id_to_row[x] for x in ids if x in id_to_row]
        for p in predecessors[r]:
            successors[p].append(r)
    for r in range(3, 27):
        es = '=0' if not predecessors[r] else '=MAX(' + ','.join(f'I{p}' for p in predecessors[r]) + ')'
        put('05_Фаза5', f'H{r}', es)
        put('05_Фаза5', f'I{r}', f'=H{r}+C{r}')
        ls = '=MAX($I$3:$I$26)-C' + str(r) if not successors[r] else '=MIN(' + ','.join(f'J{s}' for s in successors[r]) + f')-C{r}'
        put('05_Фаза5', f'J{r}', ls)
        put('05_Фаза5', f'K{r}', f'=J{r}+C{r}')
        put('05_Фаза5', f'L{r}', f'=J{r}-H{r}')
        put('05_Фаза5', f'O{r}', f'=WORKDAY(DATE(2027,1,11),M{r})')
        put('05_Фаза5', f'P{r}', f'=WORKDAY(DATE(2027,1,11),N{r}-1)')
    put('05_Фаза5', 'B28', '=MAX(N3:N26)')
    put('05_Фаза5', 'B29', '=WORKDAY(DATE(2027,1,11),B28-1)')
    ws['B29'].number_format = 'ДД.ММ.ГГГГ'

    # Planned role-based dates and person-hours, not an actual time log.
    for r in range(3, 27):
        put('RACI_Журнал', f'E{r}', f"='05_Фаза5'!O{r}")
        put('RACI_Журнал', f'F{r}', f"='05_Фаза5'!P{r}")
        put('RACI_Журнал', f'G{r}', f"='05_Фаза5'!C{r}*8*SUM('05_Фаза5'!E{r}:G{r})")
        wb['RACI_Журнал'][f'E{r}'].number_format = 'ДД.ММ.ГГГГ'
        wb['RACI_Журнал'][f'F{r}'].number_format = 'ДД.ММ.ГГГГ'
        wb['05_Фаза5'][f'O{r}'].number_format = 'ДД.ММ.ГГГГ'
        wb['05_Фаза5'][f'P{r}'].number_format = 'ДД.ММ.ГГГГ'

    # Variant 5 TOPSIS: AHP pairwise weights and distances from the input scores.
    for i, r in enumerate(range(8, 13)):
        pairwise_row = 17 + i
        geomeans = ','.join(f'GEOMEAN($B${mr}:$F${mr})' for mr in range(17, 22))
        put('ЛР4_TOPSIS', f'B{r}', f'=GEOMEAN(B{pairwise_row}:F{pairwise_row})/SUM({geomeans})')
    for r in range(3, 6):
        plus, minus = [], []
        for j, weight_row in enumerate(range(8, 13)):
            col = chr(ord('B') + j)
            norm = f'({col}{r}/SQRT(SUMSQ({col}$3:{col}$5))*$B${weight_row})'
            ideal = f'(MAX({col}$3:{col}$5)/SQRT(SUMSQ({col}$3:{col}$5))*$B${weight_row})'
            nadir = f'(MIN({col}$3:{col}$5)/SQRT(SUMSQ({col}$3:{col}$5))*$B${weight_row})'
            plus.append(f'({norm}-{ideal})^2')
            minus.append(f'({norm}-{nadir})^2')
        put('ЛР4_TOPSIS', f'G{r}', f'=SQRT(SUM({",".join(plus)}))')
        put('ЛР4_TOPSIS', f'H{r}', f'=SQRT(SUM({",".join(minus)}))')
        put('ЛР4_TOPSIS', f'I{r}', f'=H{r}/(G{r}+H{r})')
    put('ЛР4_TOPSIS', 'B22', '=INDEX(A3:A5,MATCH(MAX(I3:I5),I3:I5,0))')

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = 'auto'
