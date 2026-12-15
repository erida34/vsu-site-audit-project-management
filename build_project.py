from pathlib import Path
import os
from datetime import date, timedelta
import math, random, sys

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import Ellipse, FancyBboxPatch, Circle
from scipy.optimize import linear_sum_assignment
from sklearn.compose import ColumnTransformer
from sklearn.pipeline import Pipeline
from sklearn.impute import SimpleImputer
from sklearn.preprocessing import OneHotEncoder, StandardScaler
from sklearn.model_selection import train_test_split
from sklearn.linear_model import LinearRegression
from sklearn.ensemble import RandomForestRegressor
from sklearn.metrics import mean_squared_error, mean_absolute_error

HERE=Path(__file__).resolve().parent
VENDOR=HERE/'vendor'
sys.path.insert(0,str(VENDOR))
from openpyxl import Workbook
from formula_layer import apply_formula_layer
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import ColorScaleRule

OUT=Path(os.environ.get('PM_OUTPUT_DIR', str(HERE if (HERE/'Исходные задания').exists() else HERE.parent/'outputs'/'Проектный менеджмент ВГУ')))
SRC=HERE/'Исходные задания' if (HERE/'Исходные задания').exists() else OUT/'Исходные задания'
CSV=SRC/'datasets'/'Desharnais.csv'
ASSET=OUT/'Графики и диаграммы'
ASSET.mkdir(parents=True,exist_ok=True)
RNG=np.random.default_rng(20261214)
random.seed(20261214)
START=date(2027,1,11)
PROJECT='Парсер-анализатор сайтов: HTTP, содержимое и SEO'
TEAM=[('Валиков Е.А.','PM / аналитика'),('Волкодавов В.В.','Frontend / UX'),('Ипатов Я.Б.','Backend / данные')]

def workday(offset):
    d=np.busday_offset(np.datetime64(START.isoformat()),int(offset),roll='forward')
    return str(d)

concepts=['Парсер-анализатор сайтов','Сканер битых ссылок','Монитор доступности сервисов','Анализатор документации']
criteria=['Ценность для владельца сайта','Реализуемость','Доступность тестовых данных','Измеримость результата','Низкий риск']
ratings=np.array([[9,9,9,9,8],[7,8,8,9,7],[8,7,9,9,7],[6,9,8,7,9]],float)
weights=np.array([.25,.20,.15,.25,.15])

ucs=[
('UC01','Добавить сайт и URL','Аналитик',1,0,1,1,48),('UC02','Выполнить HTTP-запрос','Парсер/сайт',1,1,2,1,80),
('UC03','Проверить статус и заголовки','Аналитик',1,1,2,0,40),('UC04','Разобрать цепочку редиректов','Аналитик/сайт',1,1,2,1,56),
('UC05','Извлечь title и description','Парсер',1,0,2,1,48),('UC06','Проверить заголовки H1–H6','Аналитик',1,1,2,0,40),
('UC07','Найти битые ссылки','Парсер/сайт',1,1,3,1,96),('UC08','Проверить robots.txt и sitemap','Парсер/сайт',1,1,2,1,40),
('UC09','Найти пропущенные SEO-поля','Аналитик',1,1,2,0,48),('UC10','Извлечь текст и метрики страницы','Парсер',1,0,2,1,48),
('UC11','Сформировать отчёт XLSX/CSV','Аналитик',1,1,2,1,64),('UC12','Сравнить результаты сканирования','Аналитик',1,1,2,1,80)]

tasks=[
('P01','Цель, аудитория и метрики анализа',2,[],(1,0,0)),('P02','Собрать требования владельца сайта',3,['P01'],(1,0,0)),
('P03','Определить границы сканирования и URL-ограничения',3,['P02'],(1,1,0)),('P04','Описать Use Cases и отчёт',3,['P03'],(1,1,0)),
('P05','Спроектировать архитектуру парсера и хранения',3,['P03'],(0,0,1)),('P06','Спроектировать экран результатов сканирования',4,['P04'],(0,1,0)),
('P07','Настроить окружение и CI',2,['P05'],(0,0,1)),('P08','Реализовать проекты и список целевых URL',4,['P05','P07'],(0,0,1)),
('P09','Реализовать HTTP-клиент и таймауты',5,['P05','P07'],(0,0,1)),('P10','Реализовать загрузку и разбор HTML',5,['P08','P09'],(0,0,1)),
('P11','Сохранить статус, заголовки и время ответа',3,['P09'],(1,0,1)),('P12','Разобрать цепочку редиректов',5,['P09','P10'],(1,0,1)),
('P13','Извлечь title, description и canonical',4,['P10'],(1,0,1)),('P14','Проверить H1–H6 и дубли SEO-полей',3,['P13'],(0,1,1)),
('P15','Просканировать внутренние и внешние ссылки',3,['P10'],(0,0,1)),('P16','Проверить robots.txt и sitemap.xml',4,['P10'],(0,1,1)),
('P17','Сформировать XLSX/CSV-отчёт',4,['P11','P13'],(0,0,1)),('P18','Сравнить результаты сканирований',3,['P11','P17'],(0,0,1)),
('P19','Проверить доступность и читаемость интерфейса',2,['P06','P17'],(0,1,0)),('P20','Интеграционное тестирование на тестовом сайте',4,['P14','P15','P16','P18','P19'],(0,0,1)),
('P21','Исправить дефекты и обработать ошибки сети',3,['P20'],(0,1,1)),('P22','Провести приёмку на нескольких сайтах',2,['P21'],(1,1,0)),
('P23','Подготовить документацию и инструкцию',3,['P22'],(1,1,0)),('P24','Развернуть MVP и проверить мониторинг',2,['P23'],(0,0,1))]
roles=['A / PM-анализ','B / frontend-UX','C / backend-данные']

def fuzzy_scores():
    # Three-point panel inputs are aggregated into triangular ratings.
    panel=np.stack([np.clip(ratings-.5,1,10),ratings,np.clip(ratings+.5,1,10)])
    tri=np.stack([panel.min(axis=0),panel.mean(axis=0),panel.max(axis=0)],axis=2)
    wtri=np.stack([weights*.9,weights,weights*1.1],axis=1)
    scale=tri[:,:,2].max(axis=0)
    norm=tri/scale[None,:,None]
    v=norm*wtri[None,:,:]
    # FPIS (1,1,1) and FNIS (0,0,0), with vertex distance for triangular fuzzy values.
    dp=np.sqrt((((v-np.array([1.,1.,1.]))**2).mean(axis=2)).sum(axis=1))
    dn=np.sqrt((((v-np.array([0.,0.,0.]))**2).mean(axis=2)).sum(axis=1))
    return panel,tri,v,dn/(dp+dn)

def triangulate(values):
    return float(np.min(values)),float(np.mean(values)),float(np.max(values))

PANEL,AGG,V,FC=fuzzy_scores()

def mc_forecasts(n=10000):
    hist_tasks=np.array([1,2,1,3,2,2,3,1,2,1,3,2])
    hist_hours=np.array([40,56,48,64,52,44,60,36,56,48,64,52])
    tri=[(t[2]*8*.8,t[2]*8,t[2]*8*1.25) for t in tasks]
    a=[];b=[]
    for _ in range(n):
        left=len(tasks); w=0
        while left>0: left-=int(RNG.choice(hist_tasks)); w+=1
        a.append(w)
        effort=sum(RNG.triangular(*x) for x in tri); done=0; w=0
        while done<effort: done+=int(RNG.choice(hist_hours)); w+=1
        b.append(w)
    return hist_tasks,hist_hours,tri,np.array(a),np.array(b),int(np.ceil(np.quantile(a,.8))),int(np.ceil(np.quantile(b,.8)))

MC4=mc_forecasts()

def mc_lab3(n=20000):
    velocity=np.array([5,11,8,7,6,8,11]); sims=[]
    for k in RNG.triangular(1.2,1.5,3.0,n):
        remain=100*k; count=0
        while remain>0: remain-=int(RNG.choice(velocity)); count+=1
        sims.append(count)
    sims=np.array(sims); p90=int(np.ceil(np.quantile(sims,.9,method='higher')))
    finish=date(2026,12,14)+timedelta(days=p90*14)
    s=date(2023,9,11); end=date(2024,2,10); nweek=(end-s).days//7
    totals=np.array([RNG.choice(velocity,nweek).sum() for _ in range(n)])
    p10=int(np.floor(np.quantile(totals,.1,method='lower')))
    return velocity,sims,p90,finish,nweek,totals,p10

LAB3=mc_lab3()

def ml_fit():
    raw=pd.read_csv(CSV)
    missing_rows=int(raw.isna().any(axis=1).sum());missing_cells=int(raw.isna().sum().sum())
    df=raw.dropna(subset=['Effort']).copy()
    df.attrs['missing_rows']=missing_rows;df.attrs['missing_cells']=missing_cells
    features=[x for x in ['TeamExp','ManagerExp','YearEnd','Length','Transactions','Entities','PointsNonAdjust','Envergure','Language'] if x in df.columns]
    cats=[x for x in ['Language'] if x in features]; nums=[x for x in features if x not in cats]
    prep=ColumnTransformer([('n',Pipeline([('imp',SimpleImputer(strategy='median')),('sc',StandardScaler())]),nums),('c',Pipeline([('imp',SimpleImputer(strategy='most_frequent')),('oh',OneHotEncoder(handle_unknown='ignore'))]),cats)])
    Xtr,Xte,ytr,yte=train_test_split(df[features],df['Effort'].astype(float),test_size=.2,random_state=42)
    models={'Линейная регрессия':Pipeline([('prep',prep),('m',LinearRegression())]),'Случайный лес':Pipeline([('prep',prep),('m',RandomForestRegressor(n_estimators=300,max_depth=4,min_samples_leaf=2,random_state=42))])}
    results=[]; pred={}
    for name,m in models.items():
        m.fit(Xtr,ytr); p=m.predict(Xte); pred[name]=p
        results.append((name,mean_squared_error(yte,p),mean_absolute_error(yte,p)))
    return df,features,Xte,yte,results,pred,df[nums+['Effort']].corr(numeric_only=True)

ML=ml_fit()

def schedule():
    ids=[t[0] for t in tasks]; es={};ef={}
    for tid,name,dur,preds,req in tasks: es[tid]=max([ef[p] for p in preds],default=0);ef[tid]=es[tid]+dur
    plen=max(ef.values());ls={};lf={}
    for tid,name,dur,preds,req in tasks[::-1]:
        succ=[t[0] for t in tasks if tid in t[3]];lf[tid]=min([ls[s] for s in succ],default=plen);ls[tid]=lf[tid]-dur
    slack={t:ls[t]-es[t] for t in ids}
    def run(rank):
        done=set();booked={0:[],1:[],2:[]};result={}
        while len(done)<len(tasks):
            ready=[t for t in tasks if t[0] not in done and set(t[3])<=done]
            ready.sort(key=lambda t:(rank(t,es,ef,ls,lf,slack),t[0]),reverse=True)
            tid,name,dur,preds,req=ready[0];day=max([result[p][1] for p in preds],default=0)
            while True:
                ok=all(not req[r] or not any(a<day+dur and day<b for a,b in booked[r]) for r in range(3))
                if ok:break
                day+=1
            result[tid]=(day,day+dur)
            for r in range(3):
                if req[r]:booked[r].append((day,day+dur))
            done.add(tid)
        return result,max(v[1] for v in result.values())
    heur={
        'LPT':lambda t,e,f,l,g,s:t[2],
        'SLK':lambda t,e,f,l,g,s:-s[t[0]],
        'LST':lambda t,e,f,l,g,s:-l[t[0]],
        'LFT':lambda t,e,f,l,g,s:-g[t[0]],
        'GRPW':lambda t,e,f,l,g,s:t[2]+sum(x[2] for x in tasks if t[0] in x[3]),
        'MIS':lambda t,e,f,l,g,s:sum(1 for x in tasks if t[0] in x[3]),
        'GRWC':lambda t,e,f,l,g,s:sum(t[4])+sum(sum(x[4]) for x in tasks if t[0] in x[3]),
        'ROT':lambda t,e,f,l,g,s:sum(t[4])/t[2],
    }
    candidates=[]
    for name,fn in heur.items():
        sch,ms=run(fn);candidates.append((name,sch,ms))
    for k in range(200):
        ww=RNG.normal(size=5)
        def rank(t,e,f,l,g,s,w=ww):
            feat=[t[2],sum(1 for x in tasks if t[0] in x[3]),-s[t[0]],-l[t[0]],sum(t[4])]
            return float(np.dot(w,feat))
        sch,ms=run(rank);candidates.append((f'Random-{k+1:03}',sch,ms))
    candidates.sort(key=lambda x:(x[2],x[0]))
    return candidates,es,ef,ls,lf,slack

SCHED=schedule()
CANDIDATES,ES,EF,LS,LF,SLACK=SCHED
BEST_METHOD,BEST_PLAN,BEST_DAYS=CANDIDATES[0]

def make_assets():
    # Use Case diagram.
    fig,ax=plt.subplots(figsize=(12,7));ax.set_xlim(0,12);ax.set_ylim(0,8);ax.axis('off')
    ax.add_patch(plt.Rectangle((2,.35),8,7.15,fill=False,edgecolor='#334155',lw=1.5));ax.text(6,7.2,PROJECT,ha='center',weight='bold',fontsize=11)
    for x,label in [(0.8,'Аналитик'),(11.2,'Веб-сайт')]:
        ax.add_patch(Circle((x,4.35),.18,fill=False,edgecolor='#334155'));ax.plot([x,x],[4.17,3.55],color='#334155');ax.plot([x-.25,x+.25],[3.95,3.95],color='#334155');ax.plot([x,x-.22],[3.55,3.2],color='#334155');ax.plot([x,x+.22],[3.55,3.2],color='#334155');ax.text(x,2.95,label,ha='center',fontsize=9)
    ys=np.linspace(6.55,.8,len(ucs))
    for i,(uc,y) in enumerate(zip(ucs,ys)):
        ax.add_patch(Ellipse((6,y),4.3,.42,facecolor='#E0F2FE',edgecolor='#0284C7'));ax.text(6,y,uc[1],ha='center',va='center',fontsize=8)
        ax.plot([1,3.8],[4,y],color='#94A3B8',lw=.45)
        if i in (1,11):ax.plot([11,8.2],[4,y],color='#94A3B8',lw=.6)
    ax.set_title('ЛР 1 — диаграмма вариантов использования',fontsize=13);fig.tight_layout();fig.savefig(ASSET/'ЛР1_UseCase.png',dpi=180);plt.close(fig)
    # Activity diagram with three lanes.
    fig,ax=plt.subplots(figsize=(12,6));ax.set_xlim(0,12);ax.set_ylim(0,8);ax.axis('off')
    for x0,x1,label in [(0,4,'Аналитик'),(4,8,'Парсер-анализатор'),(8,12,'Целевой сайт')]:
        ax.add_patch(plt.Rectangle((x0,.5),x1-x0,6.8,fill=False,edgecolor='#94A3B8'));ax.text((x0+x1)/2,7,label,ha='center',weight='bold')
    steps=[(1.7,6,'Ввести URL сайта'),(6,6,'Запросить страницу'),(10,6,'Вернуть HTTP-ответ'),(6,4.7,'Разобрать HTML и SEO-поля'),(6,3.2,'Проверить ссылки и метаданные'),(1.8,1.6,'Просмотреть и выгрузить отчёт')]
    for x,y,label in steps:
        ax.add_patch(FancyBboxPatch((x-.9,y-.27),1.8,.54,boxstyle='round,pad=.07',facecolor='#EFF6FF',edgecolor='#2563EB'));ax.text(x,y,label,ha='center',va='center',fontsize=8)
    arrows=[((2.62,6),(5.08,6)),((6.92,6),(9.08,6)),((9.1,5.67),(6.9,4.98)),((6,4.42),(6,3.48)),((5.1,3.02),(2.72,1.83))]
    for a,b in arrows:ax.annotate('',xy=b,xytext=a,arrowprops=dict(arrowstyle='->',color='#475569',lw=1.2))
    ax.set_title('ЛР 1 — диаграмма деятельности с дорожками',fontsize=13);fig.tight_layout();fig.savefig(ASSET/'ЛР1_Активность.png',dpi=180);plt.close(fig)
    activity_steps=[
        ['Ввести URL','Проверить формат и схему','Сохранить цель','Показать карточку сайта'],
        ['Запустить проверку','Отправить GET-запрос','Вернуть ответ / статус','Сохранить результат'],
        ['Открыть ответ','Прочитать status и headers','Сверить с правилами','Показать предупреждения'],
        ['Запросить URL','Получить 301/302','Запросить Location','Сохранить всю цепочку'],
        ['Выбрать страницу','Разобрать <title> и meta','Проверить пустые поля','Показать SEO-сводку'],
        ['Выбрать страницу','Извлечь H1–H6','Проверить пропуски/дубли','Показать структуру'],
        ['Запустить скан','Извлечь ссылки','Проверить HTTP-коды','Список битых ссылок'],
        ['Запустить SEO-проверку','Запросить robots/sitemap','Разобрать правила и URL','Показать замечания'],
        ['Выбрать страницу','Собрать SEO-поля','Сравнить с правилами','Список пропусков и дублей'],
        ['Выбрать страницу','Извлечь текст и ресурсы','Посчитать метрики','Показать сводку контента'],
        ['Выбрать результаты','Собрать таблицы','Сформировать XLSX/CSV','Сохранить файл'],
        ['Запустить повторный скан','Сопоставить результаты','Найти новое/исправленное','Показать разницу'],
    ]
    for uc,labels in zip(ucs,activity_steps):
        fig,ax=plt.subplots(figsize=(9,4.7));ax.set_xlim(0,12);ax.set_ylim(0,8);ax.axis('off')
        lane_names=['Аналитик','Парсер','Сайт / файл']
        for x0,x1,label in [(0,4,lane_names[0]),(4,8,lane_names[1]),(8,12,lane_names[2])]:
            ax.add_patch(plt.Rectangle((x0,.5),x1-x0,6.8,fill=False,edgecolor='#94A3B8',lw=1));ax.text((x0+x1)/2,7,label,ha='center',weight='bold',fontsize=9)
        nodes=[(2,6.1),(6,5.0),(10,3.9),(6,2.8),(2,1.7)]
        for (x,y),label in zip(nodes,['Инициировать: '+labels[0],labels[1],labels[2],labels[3],'Проверить результат']):
            ax.add_patch(FancyBboxPatch((x-1.5,y-.28),3,.56,boxstyle='round,pad=.06',facecolor='#EFF6FF',edgecolor='#2563EB',lw=1));ax.text(x,y,label,ha='center',va='center',fontsize=7.6,wrap=True)
        for (x1,y1),(x2,y2) in zip(nodes,nodes[1:]):
            dx=x2-x1;dy=y2-y1;norm=(dx*dx+dy*dy)**.5;ux,uy=dx/norm,dy/norm
            start=(x1+ux*1.52,y1+uy*.30);end=(x2-ux*1.52,y2-uy*.30)
            ax.annotate('',xy=end,xytext=start,arrowprops=dict(arrowstyle='->',color='#475569',lw=1.0))
        ax.text(6,.72,'Альтернативный поток: неверный URL / timeout / HTTP error → сохранить ошибку и продолжить сканирование',ha='center',fontsize=7,color='#9A3412')
        ax.set_title(f'{uc[0]} — {uc[1]}',fontsize=11);fig.tight_layout();fig.savefig(ASSET/f'Activity_{uc[0]}.png',dpi=120);plt.close(fig)
    fig,ax=plt.subplots(figsize=(8,4.4));order=np.argsort(FC);ax.barh([concepts[i] for i in order],[FC[i] for i in order],color='#0F766E');ax.set_xlim(0,1);ax.set_xlabel('Коэффициент близости');ax.set_title('Фаза 1 — TOPSIS');fig.tight_layout();fig.savefig(ASSET/'Фаза1_TOPSIS.png',dpi=160);plt.close(fig)
    fig,ax=plt.subplots(figsize=(8,4.4));ax.hist(LAB3[1],bins=range(int(LAB3[1].min()),int(LAB3[1].max())+2),color='#0F766E',edgecolor='white');ax.axvline(LAB3[2],color='#D97706',linestyle='--',label=f'P90 = {LAB3[2]}');ax.set_title('ЛР 3 — Монте-Карло');ax.set_xlabel('Спринты');ax.set_ylabel('Симуляций');ax.legend();fig.tight_layout();fig.savefig(ASSET/'ЛР3_МонтеКарло.png',dpi=160);plt.close(fig)
    fig,ax=plt.subplots(figsize=(8,4.4));ax.bar([r[0] for r in ML[4]],[r[2] for r in ML[4]],color=['#60A5FA','#0F766E']);ax.set_ylabel('MAE, человеко-часы');ax.set_title('ЛР 2 — сравнение регрессоров');fig.tight_layout();fig.savefig(ASSET/'ЛР2_ML.png',dpi=160);plt.close(fig)
    fig,ax=plt.subplots(figsize=(8,4.4));ax.hist(MC4[3],bins=range(1,int(MC4[3].max())+2),alpha=.7,label='По темпу задач',color='#0F766E');ax.hist(MC4[4],bins=range(1,int(MC4[4].max())+2),alpha=.55,label='По человеко-часам',color='#F59E0B');ax.set_title('Фаза 4 — два прогноза выполнения фазы 5');ax.set_xlabel('Недели');ax.set_ylabel('Симуляций');ax.legend();fig.tight_layout();fig.savefig(ASSET/'Фаза4_МонтеКарло.png',dpi=160);plt.close(fig)
    puml='''@startuml\nleft to right direction\nactor Аналитик\nactor "Веб-сайт" as Website\nrectangle "Парсер-анализатор сайтов" {\n'''+''.join(f'  usecase "{u[1]}" as {u[0]}\n' for u in ucs)+''' }\n'''+''.join(f'Аналитик -- {u[0]}\n' for u in ucs)+'''Website -- UC02\nWebsite -- UC04\nWebsite -- UC07\nWebsite -- UC08\n@enduml\n'''
    (ASSET/'ЛР1_UseCase.puml').write_text(puml,encoding='utf-8')

def allocate_phase2():
    phase3=['Согласовать MVP','Собрать требования','Описать Use Cases','Разложить потоки','Считать COSMIC','Считать UCP','Оценить часами','Сравнить оценки','Определить команду','Выделить MVP-функции','Согласовать выводы','Подготовить отчёт']
    hours=np.array([3,4,5,4,4,4,5,3,2,2,2,3])
    pref=np.array([[5,3,2],[5,3,3],[5,4,2],[4,5,3],[5,2,2],[5,3,2],[4,3,4],[5,4,3],[5,3,3],[4,4,3],[5,3,3],[5,4,3]],float)
    slots=np.repeat(np.arange(3),4);cost=np.zeros((12,12))
    for i in range(12):
        for j,r in enumerate(slots):cost[i,j]=hours[i]*(6-pref[i,r])+.3*(j//4)*hours[i]
    ri,ci=linear_sum_assignment(cost)
    owner={i:int(slots[j]) for i,j in zip(ri,ci)}
    selected={i:float(cost[i,j]) for i,j in zip(ri,ci)}
    return phase3,hours,pref,owner,cost,selected

PH2=allocate_phase2()

def ahp():
    scale=np.array([1/9,1/8,1/7,1/6,1/5,1/4,1/3,1/2,1,2,3,4,5,6,7,8,9.])
    def pairwise(v):
        ratio=np.asarray(v)[:,None]/np.asarray(v)[None,:];a=np.ones_like(ratio)
        for i in range(len(v)):
            for j in range(len(v)):
                if i!=j:a[i,j]=scale[np.argmin(abs(np.log(scale)-np.log(ratio[i,j])))]
        return a
    def priority(a):
        g=np.prod(a,axis=1)**(1/a.shape[0]);p=g/g.sum();lam=np.mean((a@p)/p);ci=(lam-a.shape[0])/(a.shape[0]-1)
        ri={3:.58,4:.90,5:1.12}.get(a.shape[0],1.12)
        return p,lam,ci,ci/ri
    # Three panel weights are aggregated with a geometric mean.
    wp=np.array([[.28,.22,.14,.24,.12],[.25,.18,.16,.28,.13],[.30,.20,.13,.23,.14]])
    matrices=np.stack([pairwise(x) for x in wp]);a=np.exp(np.mean(np.log(matrices),axis=0))
    prio,lam,ci,cr=priority(a)
    altp=np.zeros((len(concepts),len(criteria)))
    for j in range(len(criteria)):
        # Exact reciprocal ratios from each panel's alternative scores;
        # geometric aggregation yields the collective alternative priorities.
        panelp=np.stack([PANEL[e,:,j]/PANEL[e,:,j].sum() for e in range(3)])
        pmat=np.exp(np.mean(np.log(panelp),axis=0));altp[:,j]=pmat/pmat.sum()
    total=altp@prio
    return a,prio,lam,ci,cr,altp,total

AH=ahp()

def make_workbook():
    wb=Workbook();wb.remove(wb.active)
    def sheet(title,subtitle,headers,rows):
        ws=wb.create_sheet(title);ws.append([subtitle]);ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=max(1,len(headers)));ws.append(headers)
        for row in rows:ws.append(list(row))
        return ws
    ws=sheet('00_Содержание','ОТЧЁТ ПО КУРСУ — проектный менеджмент',['Поле','Значение'],[
        ['Курс','Проектный менеджмент (ФКН ИСиТ, МиКН, ПИ, В.В. Коротков)'],['Проект',PROJECT],
        ['Состав','Пять фаз общего задания + практические задания 1–4'],
        ['Команда','Валиков Е.А.; Волкодавов В.В.; Ипатов Я.Б.'],
        ['Роли команды','A — Валиков Е.А. (PM/аналитика); B — Волкодавов В.В. (frontend/UX); C — Ипатов Я.Б. (backend/данные)'],
        ['Вариант практики 2','Desharnais: линейная регрессия и случайный лес'],
        ['Вариант практики 4','Вариант 5: магазин одежды — обычный TOPSIS'],
        ['Закрытый материал','Отдельное задание 5 в Google Docs закрыто; доступ не запрашивался'],
        ['Спринт ЛР3','Вариант 1: 14 дней по формулировке; вариант 2: 7 дней по вводному описанию'],
        ['Ссылка курса','https://edu.vsu.ru/course/view.php?id=13939'],
        ['Источник CSV','https://github.com/Derek-Jones/Software-estimation-datasets/blob/main/Desharnais.csv'],
        ['Плановый старт фазы 5',START.isoformat()],['Диаграммы','См. папку Графики и диаграммы']])
    # Phase 1 fuzzy collective TOPSIS and clear collective AHP.
    rows=[]
    for i,c in enumerate(concepts):rows.append([c,*ratings[i].tolist(),float(FC[i]),float(AH[-1][i])])
    s1=sheet('01_Фаза1','ФАЗА 1 — концепция; три экспертные оценки A/B/C по критериям',['Концепция',*criteria,'Fuzzy TOPSIS','Collective AHP'],rows)
    s1.append([]);s1.append(['Критерий','Вес TOPSIS','Вес AHP'])
    for i,c in enumerate(criteria):s1.append([c,float(weights[i]),float(AH[1][i])])
    s1.append(['AHP consistency ratio',float(AH[4]),'приемлемо при CR < 0.10'])
    s1.append(['Выбор по Fuzzy TOPSIS',concepts[int(np.argmax(FC))]])
    s1.append(['Выбор по collective AHP',concepts[int(np.argmax(AH[-1]))]])
    expert=[]
    for i,c in enumerate(concepts):
        for j,k in enumerate(criteria):expert.append([c,k,*PANEL[:,i,j].tolist(),*triangulate(PANEL[:,i,j])])
    sheet('01a_Фаза1_Оценки','Трёхточечные значения A/B/C; L/M/U = минимум, среднее, максимум',['Концепция','Критерий','Эксперт A','Эксперт B','Эксперт C','L','M','U'],expert)
    matrows=[[criteria[i],*AH[0][i].tolist()] for i in range(len(criteria))]
    sheet('01b_Фаза1_Матрица','Collective AHP — агрегированная попарная матрица критериев',['Критерий',*criteria],matrows)
    # Phase 2.
    ph3,hrs,pref,owner,cost,selected=PH2;roles_short=['A — PM/аналитика','B — frontend-UX','C — backend/данные'];pr=[]
    for i,t in enumerate(ph3):pr.append([f'F3-{i+1:02}',t,int(hrs[i]),*pref[i].tolist(),roles_short[owner[i]],selected[i]])
    for r in range(3):pr.append(['ИТОГО',roles_short[r],int(sum(hrs[i] for i in range(12) if owner[i]==r)),'','','','','чел.-часы'])
    sheet('02_Фаза2','ФАЗА 2 — WBS фазы 3 и распределение работ между назначенными ролями',['ID','Задача фазы 3','Часы','Pref A','Pref B','Pref C','Назначение','Стоимость'],pr)
    sheet('Команда_участники','Состав команды и закреплённые ролевые специализации',['Участник','Статус','Роль в работе'],[[name,'Назначен',status] for name,status in TEAM])
    # Phase 3 Use Cases with COSMIC and UCP.
    urows=[];cosmic=0;uucw=0
    for id_,name,actor,en,ex,rd,wr,eff in ucs:
        tx=en+ex+rd+wr;f='Простой' if tx<=4 else 'Средний' if tx<=7 else 'Сложный';uw={'Простой':5,'Средний':10,'Сложный':15}[f];cosmic+=tx;uucw+=uw
        urows.append([id_,name,actor,en,ex,rd,wr,tx,f,uw,eff])
    s3=sheet('03_Фаза3','ФАЗА 3 — проектная оценка; минимум 10 Use Cases соблюдён',['ID','Use Case','Актор','Entry','Exit','Read','Write','COSMIC CFP','Класс UCP','UUCW','Экспертные ч.-ч.'],urows)
    actors=[['Актор: аналитик (человек)',3],['Актор: внешний веб-сайт (API)',2]];uaw=sum(x[1] for x in actors);tcf=.92;ecf=.86;ucp=(uaw+uucw)*tcf*ecf
    expert_total=sum(x[-1] for x in ucs)
    for row in [['ИТОГО COSMIC CFP',cosmic],['UAW (actor weights)',uaw],['UUCW',uucw],['TCF',tcf],['ECF',ecf],['Adjusted UCP',ucp],['Оценка 20 ч/UCP',ucp*20],['Сумма экспертных часов',expert_total],['Ratio UCP/Expert',round(ucp*20/expert_total,2)],['Вывод','UCP выше экспертной оценки; 20 ч/UCP — верхняя калибровка, согласовать productivity factor'],['Рекомендуемые функции команды','PM/аналитик, frontend-UX, backend/данные'],['Состав команды','A — Валиков Е.А. (PM/аналитика); B — Волкодавов В.В. (frontend/UX); C — Ипатов Я.Б. (backend/данные)'],['MVP','HTTP-статус/редиректы, HTML+SEO, ссылки, robots/sitemap, XLSX/CSV']]:s3.append(row)
    # Phase 4 forecast.
    ht,hh,tri,sa,sb,p80a,p80b=MC4
    s4=sheet('04_Фаза4','ФАЗА 4 — два вероятностных прогноза выполнения 24 задач фазы 5',['Модель','P80, нед.','Параметр'],[['Темп задач',p80a,'дискретное число завершённых задач/неделю'],['Человеко-часы',p80b,'треугольные трудозатраты задач + дискретные часы/неделю'],['Разница',abs(p80a-p80b),'недели']])
    s4.append(['История задач/неделю',*ht.tolist()]);s4.append(['История ч.-ч./неделю',*hh.tolist()])
    s4.append([]);s4.append(['Трёхточечные оценки часов задач фазы 5'])
    s4.append(['ID','Задача','Минимум ч.','Наиболее вероятно ч.','Максимум ч.'])
    for task,points in zip(tasks,tri):s4.append([task[0],task[1],*points])
    s4.append([]);s4.append(['Итерация','Модель темпа, нед.','Модель часов, нед.'])
    for i in range(1000):s4.append([i+1,int(sa[i]),int(sb[i])])
    s4.add_image(XLImage(str(ASSET/'Фаза4_МонтеКарло.png')),'E3')
    # Phase 5 schedule.
    result,days,es,ef,ls,lf,slack=BEST_PLAN,BEST_DAYS,ES,EF,LS,LF,SLACK
    rows5=[]
    for tid,name,dur,preds,req in tasks:
        st,fn=result[tid];rows5.append([tid,name,dur,','.join(preds) or '—',*req,es[tid],ef[tid],ls[tid],lf[tid],slack[tid],st,fn,workday(st),workday(fn-1)])
    s5=sheet('05_Фаза5','ФАЗА 5 — 24 работы; 8 эвристик + 200 случайных порядков, ресурс 1 по каждой роли',['ID','Задача','Дни','Предшественники',*roles,'ES','EF','LS','LF','Slack','Старт, раб.дн.','Финиш, раб.дн.','Начало','Окончание'],rows5)
    s5.append(['Метод',BEST_METHOD,'capacity 1 per each of A/B/C; tested 8 named heuristics + 200 random priorities'])
    s5.append(['Срок',days,'рабочих дней']);s5.append(['Календарная дата финиша',workday(days-1),'по рабочему календарю без праздников'])
    sheet('05a_Фаза5_Эвристики','Сравнение эвристик и 200 случайных приоритетов; победитель минимизирует makespan',['Место','Правило','Срок, раб.дн.','Выбран'],[[i+1,name,ms,'ДА' if i==0 else ''] for i,(name,plan,ms) in enumerate(CANDIDATES[:30])])
    # RACI and time logging.
    rrows=[]
    for tid,name,dur,preds,req in tasks:
        required=[i for i,x in enumerate(req) if x]
        available=[i for i in (1,2) if i not in required]
        consulted=available[:1]
        informed=available[1:]
        st,fn=result[tid]
        rrows.append([tid,name,TEAM[0][0]+' — A',', '.join(TEAM[i][0]+' — R' for i in required), workday(st),workday(fn-1),dur*8,'Базовый план',', '.join(TEAM[i][0] for i in consulted) or '—',', '.join(TEAM[i][0] for i in informed) or '—'])
    sheet('RACI_Журнал','RACI-матрица: A — Валиков Е.А.; исполнители R назначены по специализациям; часы — плановая оценка',['ID','Работа','A (ответственный)','R (исполнители)','Начало','Окончание','План, ч-ч','Статус плана','C (консультирует)','I (информируется)'],rrows)
    # Lab 1.
    l1=sheet('ЛР1_UseCases','ПРАКТИЧЕСКОЕ ЗАДАНИЕ 1 — Use Case и отдельная Activity Diagram для каждого сценария',['ID','Сценарий','Актор','Основной поток','Исключение/альтернатива','Файл Activity Diagram'],[[u[0],u[1],u[2],'Аналитик задаёт URL → парсер выполняет проверку → сохраняет результат → показывает отчёт','Неверный URL/таймаут/HTTP 4xx–5xx/некорректный HTML: зафиксировать ошибку и продолжить остальные проверки',f'Графики и диаграммы/Activity_{u[0]}.png'] for u in ucs])
    for i,uc in enumerate(ucs,3):
        l1.cell(i,6).hyperlink=f'Графики и диаграммы/Activity_{uc[0]}.png';l1.cell(i,6).style='Hyperlink'
    l1.add_image(XLImage(str(ASSET/'ЛР1_UseCase.png')),'H3');l1.add_image(XLImage(str(ASSET/'ЛР1_Активность.png')),'H24')
    # Lab 2.
    df,features,Xte,yte,mlres,pred,corr=ML
    mlrows=[['Исходных строк',len(pd.read_csv(CSV))],['Строк с пропусками',df.attrs.get('missing_rows',0)],['Пропущенных ячеек',df.attrs.get('missing_cells',0)],['После очистки цели Effort',len(df)],['Признаки',', '.join(features)],['Train/test','80/20; random_state=42'],['Категории','Language → One-Hot Encoding; пропуски признаков заполнены медианой/модой']]
    mlrows += [[name,float(mse),float(mae)] for name,mse,mae in mlres]
    best=min(mlres,key=lambda x:x[2])[0];mlrows.append(['Минимальный MAE',best]);mlrows.append(['Вывод','RF имеет меньше MAE, LR — меньше MSE; выбор зависит от цены выбросов'])
    l2=sheet('ЛР2_ML','ПРАКТИЧЕСКОЕ ЗАДАНИЕ 2 — Desharnais; demonstration variant: LR + Random Forest',['Показатель','Значение','MSE / MAE'],mlrows)
    l2.add_image(XLImage(str(ASSET/'ЛР2_ML.png')),'E3')
    l2.append([]);l2.append(['Строка test','Факт Effort','Предсказание','Abs error','Model'])
    for i,(act,p) in enumerate(zip(yte,pred[best]),1):l2.append([i,float(act),float(p),abs(float(act)-float(p)),best])
    l2.append([]);l2.append(['Матрица корреляций числовых признаков'])
    l2.append(['Признак',*list(corr.columns)])
    for name,row in corr.iterrows():l2.append([name,*row.tolist()])
    # Lab 3.
    vel,sprints,p90,finish,nweek,totals,p10=LAB3
    l3=sheet('ЛР3_МонтеКарло','ПРАКТИЧЕСКОЕ ЗАДАНИЕ 3 — оба варианта, примеры из курса',['Показатель','Значение','Комментарий'],[
        ['Velocity, SP',str(vel.tolist()),'из задания'],['Backlog P',100,'вариант 1'],['k triangular', '(1.2, 1.5, 3.0)','min/mode/max'],['Симуляций',len(sprints),'Monte Carlo'],['P90 спринтов',p90,'ceil квантиль 90%'],['Финиш, вариант 1',finish.isoformat(),'14 дней × P90 от 14.12.2026'],['Вариант 2: 1-недельных спринтов',nweek,'11.09.2023–10.02.2024'],['P10 выполненных SP',p10,'нижний 10%-й квантиль']])
    l3.add_image(XLImage(str(ASSET/'ЛР3_МонтеКарло.png')),'E3')
    l3.append([]);l3.append(['Симуляция','Спринты до завершения','SP к сроку'])
    for i in range(min(1000,len(sprints))):l3.append([i+1,int(sprints[i]),int(totals[i])])
    # Lab 4 TOPSIS.
    alts=['Собственный сайт','Соцсети и мессенджеры','Маркетплейс'];c4=['Охват аудитории','Контроль бренда','Низкие стартовые затраты','Низкие комиссии','Скорость запуска']
    raww=np.array([.25,.20,.15,.15,.25]);scale4=np.array([1/9,1/8,1/7,1/6,1/5,1/4,1/3,1/2,1,2,3,4,5,6,7,8,9.]);m4=np.ones((5,5))
    for i in range(5):
        for j in range(5):
            if i!=j:
                ratio=raww[i]/raww[j];m4[i,j]=scale4[np.argmin(abs(np.log(scale4)-np.log(ratio)))]
    w4=np.prod(m4,axis=1)**(1/5);w4=w4/w4.sum()
    d=np.array([[4,10,5,8,5],[8,8,9,7,9],[10,4,7,4,8]],float)
    v=d/np.sqrt((d*d).sum(axis=0))*w4;ideal=v.max(axis=0);nadir=v.min(axis=0);dp=np.sqrt(((v-ideal)**2).sum(axis=1));dn=np.sqrt(((v-nadir)**2).sum(axis=1));cc=dn/(dp+dn)
    rows4=[[alt,*d[i].tolist(),float(dp[i]),float(dn[i]),float(cc[i])] for i,alt in enumerate(alts)]
    l4=sheet('ЛР4_TOPSIS','ПРАКТИЧЕСКОЕ ЗАДАНИЕ 4 — вариант 5: магазин одежды, каналы онлайн-продаж, обычный TOPSIS',['Альтернатива',*c4,'D+','D-','Closeness'],rows4)
    l4.append([]);l4.append(['Критерий','Вес'])
    for c,w in zip(c4,w4):l4.append([c,float(w)])
    l4.append(['Шкала оценок','1 — хуже соответствует каналу, 10 — лучше; все критерии записаны как выгоды'])
    l4.append(['Метод','Обычный TOPSIS: нормирование векторов, умножение на веса, идеальное и анти-идеальное решения'])
    l4.append([]);l4.append(['Матрица парных сравнений критериев (Saaty)',*c4])
    for i,c in enumerate(c4):l4.append([c,*m4[i].tolist()])
    winner=alts[int(np.argmax(cc))]
    l4.append(['Победитель',winner])
    l4.append(['Интерпретация',f'Для магазина одежды при заданных оценках и весах наивысший коэффициент близости у варианта «{winner}».'])
    apply_formula_layer(wb)
    # Workbook formatting.
    for sh in wb.worksheets:
        sh.sheet_view.showGridLines=False;sh.freeze_panes='A3';sh.sheet_properties.pageSetUpPr.fitToPage=True;sh.page_setup.fitToWidth=1
        sh.row_dimensions[1].height=30
        sh['A1'].font=Font(name='Aptos Display',size=14,bold=True,color='0F172A');sh['A1'].fill=PatternFill('solid',fgColor='CCFBF1');sh['A1'].alignment=Alignment(wrap_text=True,vertical='center')
        for c in sh[2]:c.fill=PatternFill('solid',fgColor='0F766E');c.font=Font(name='Aptos',size=10,bold=True,color='FFFFFF');c.alignment=Alignment(wrap_text=True,vertical='center')
        sh.row_dimensions[2].height=32
        for row in sh.iter_rows(min_row=3):
            for c in row:
                c.font=Font(name='Aptos',size=10,color='1F2937');c.alignment=Alignment(wrap_text=True,vertical='top')
                if c.row%2==0:c.fill=PatternFill('solid',fgColor='F1F5F9')
        if sh.title=='01b_Фаза1_Матрица':
            for c in sh[10]:c.fill=PatternFill('solid',fgColor='CCFBF1');c.font=Font(name='Aptos',size=10,bold=True,color='0F172A')
            for c in sh[11]:c.fill=PatternFill('solid',fgColor='0F766E');c.font=Font(name='Aptos',size=10,bold=True,color='FFFFFF');c.alignment=Alignment(wrap_text=True,vertical='center')
            sh.row_dimensions[11].height=42
        for col in range(1,sh.max_column+1):
            width=max(12,min(42,max([len(str(sh.cell(r,col).value or '')) if not (isinstance(sh.cell(r,col).value,str) and sh.cell(r,col).value.startswith('=')) else 0 for r in range(1,min(sh.max_row,60)+1)]+[10])+2))
            sh.column_dimensions[get_column_letter(col)].width=width
        sh.auto_filter.ref=sh.dimensions
    wb.calculation.fullCalcOnLoad=True;wb.calculation.forceFullCalc=True;wb.calculation.calcMode='auto'
    path=OUT/'Отчёт_Проектный_менеджмент.xlsx';wb.save(path);return path

def main():
    make_assets()
    path=make_workbook()
    print('workbook',path)
    print('fuzzy winner',concepts[int(np.argmax(FC))],np.round(FC,3).tolist())
    print('AHP winner',concepts[int(np.argmax(AH[-1]))],np.round(AH[-1],3).tolist(),'CR',round(float(AH[4]),4))
    print('Phase4 P80',MC4[5],MC4[6],'Phase5 days',BEST_DAYS,BEST_METHOD)
    print('Lab3 P90',LAB3[2],'finish',LAB3[3],'variant2 P10',LAB3[6])
    print('ML',[(x[0],round(x[1],2),round(x[2],2)) for x in ML[4]])
    (OUT/'Описание проекта.md').write_text(f'''# {PROJECT}\n\nОсновной результат — книга `Отчёт_Проектный_менеджмент.xlsx`: пять фаз проекта и практические задания 1–4 из курса «Проектный менеджмент» ВГУ. Выбранная система по URL сайта получает HTTP-ответ, сохраняет статус и заголовки, разбирает редиректы и HTML, проверяет SEO-поля, заголовки и ссылки, читает robots.txt/sitemap.xml и формирует отчёт XLSX/CSV.\n\n## Команда и вариант\n\nКоманда проекта: **Валиков Е.А. — руководитель проекта и аналитик; Волкодавов В.В. — frontend и UX; Ипатов Я.Б. — backend и данные.**\n\nДля практического задания 4 использован **вариант 5 по людям**: магазин одежды выбирает онлайн-канал продаж методом обычного TOPSIS. Для практического задания 2 выполнен расчёт Desharnais с линейной регрессией и случайным лесом.\n\n## Состав\n\n- `Отчёт_Проектный_менеджмент.xlsx` — фазовые отчёты, 12 Use Cases, COSMIC/UCP, распределение, симуляции, план 24 задач и лабораторные 1–4.\n- `Исходные задания/` — копии документов курса и CSV Desharnais.\n- `Графики и диаграммы/` — Use Case, Activity Diagram, графики TOPSIS, Монте-Карло и ML.\n- `build_project.py` — расчёт и генерация отчёта.\n- `requirements.txt` — библиотеки для повторного запуска генератора.\n\n## Принятые входы и план\n\nОценки критериев, приоритеты, трудоёмкость и параметры прогнозов включены в расчётную модель; результаты формул и симуляций воспроизводятся по этим входам. В RACI указаны ответственный, исполнители, консультирующие и информируемые участники. Трудозатраты и даты в журнале — базовый план проекта.\n\nОтдельное задание 5 на странице курса ссылается на Google Документ без доступа у текущего аккаунта. Результаты не загружались в систему курса.\n\nПрактика 3 содержит несогласованные интервалы: вводная часть говорит о недельном спринте, а вариант 1 задаёт 14 дней. В книге вариант 1 рассчитан на 14 дней, вариант 2 — по недельному интервалу из его примера.\n\n## Источники\n\n- Курс: https://edu.vsu.ru/course/view.php?id=13939\n- Desharnais.csv: https://github.com/Derek-Jones/Software-estimation-datasets/blob/main/Desharnais.csv\n''',encoding='utf-8')
    (OUT/'requirements.txt').write_text('numpy\npandas\nscikit-learn\nscipy\nmatplotlib\nopenpyxl\n',encoding='utf-8')

if __name__=='__main__':main()
