"""261210 AMD#1. Run: python backpack_curves.py (numpy, matplotlib)."""
from pathlib import Path
import csv
import numpy as np
import matplotlib.pyplot as plt
from matplotlib import font_manager

ROOT = Path(__file__).resolve().parent
# label, seed, base sale, first-growth days, regrowth days, repeated extra chance
CROPS = [
    ("土豆", 50, 80, 6, 0, .2), ("防风草", 20, 35, 4, 0, 0),
    ("甘蓝", 70, 110, 6, 0, 0), ("花椰菜", 80, 175, 12, 0, 0),
    ("青豆", 60, 40, 10, 3, 0), ("郁金香", 20, 30, 6, 0, 0),
    ("蓝爵", 30, 50, 7, 0, 0), ("草莓", 100, 120, 8, 4, .02)]
CLOSED = {3, 10, 13, 17, 24}
FISH = np.array([0]+[15]*27)
FISH[[12,23]] = 0
FISH[[9,10,11,20,21,22]] = 20
assert FISH.sum() == 405
TASK = np.zeros(28)
TASK[[4,10]] = [100,250]
PROB = np.array([.6942,.1958,.11])


def value(price, extra):
    return np.floor(price[:,None]*np.array([1,1.25,1.5])) @ PROB + price*extra/(1-extra)


def evaluate(crop, seed, sale, bridge_seed=None):
    name, _, _, grow, again, extra = crop
    buy, receive = np.zeros(28), np.zeros(28)
    sow = 13 if name == "草莓" else 5
    while sow + grow <= 28:
        shop = sow
        if name != "草莓":
            while shop in CLOSED:
                shop -= 1
        buy[shop-1] += 15
        harvest = sow + grow
        while harvest <= 28:
            if harvest < 28:
                receive[harvest] += 15  # day h harvested, cash on day h+1
            if not again:
                break
            harvest += again
        if again:
            break
        sow += grow
    starter = np.zeros(28)
    starter[5] = 15
    catch = np.r_[0,FISH[:-1]]
    net = TASK + catch*57.1 + starter*value(np.array([35]),0)[0] + value(sale,extra)[:,None]*receive - seed[:,None]*buy
    floor_net = TASK + catch*30 + starter*35 + sale[:,None]*receive - seed[:,None]*buy
    if bridge_seed is not None:
        # Spring 5 and 9: continue the familiar starter crop until the festival.
        for sow in (5,9):
            net[:,sow-1] -= 15*bridge_seed
            floor_net[:,sow-1] -= 15*bridge_seed
            net[:,sow+4] += 15*value(np.array([35]),0)[0]
            floor_net[:,sow+4] += 15*35
    needed = np.zeros_like(net)
    for j in range(26,-1,-1):
        needed[:,j] = np.maximum(0,needed[:,j+1]-floor_net[:,j+1])
    capacity = 500 + np.cumsum(net,axis=1) - needed
    first = np.zeros(len(seed),int)
    final = first.copy()
    for j in range(28):
        if j+1 in CLOSED:
            continue
        first[(first==0)&(capacity[:,j]>=2000)] = j+1
        final[(first>0)&(final==0)&(capacity[:,j]>=12000)] = j+1
    return capacity,first,final


def write(name,header,rows):
    with (ROOT/name).open("w",newline="",encoding="utf-8-sig") as out:
        w=csv.writer(out); w.writerow(header); w.writerows(rows)


def run():
    before=[evaluate(c,np.array([c[1]]),np.array([c[2]])) for c in CROPS]
    ref=before[0][0][0]; day1,day2=int(before[0][1][0]),int(before[0][2][0])
    end=max(int(x[2][0]) or 28 for x in before)
    scale=np.where(np.arange(1,end+1)<=day1,2000.,10000.)
    summary, daily, curves=[],[],[]
    for crop,(original,b1,b2) in zip(CROPS,before):
        name,s,p=crop[:3]
        # Integer search box; protect the reference crop and common starter sale price.
        seeds=np.arange((s+1)//2,3*s//2+1) if name!="土豆" else [s]
        prices=np.arange((p+1)//2,3*p//2+1) if name not in ("土豆","防风草") else [p]
        seed,sale=np.meshgrid(seeds,prices); seed,sale=seed.ravel(),sale.ravel()
        caps,first,final=evaluate(crop,seed,sale)
        diffs=np.abs(caps[:,:end]-ref[:end])
        error=(diffs/scale).max(axis=1)
        olderr=np.max(np.abs(original[0,:end]-ref[:end])/scale)
        adjustment=abs(seed/s-1)+abs(sale/p-1)
        same=(first==day1)&(final==day2)
        passes=(error<=.05+1e-12)&same
        # Accept the smallest intervention if feasible. Otherwise show the minimax residual.
        if np.any(passes):
            eligible=np.flatnonzero(passes)
            k=eligible[np.lexsort((error[eligible],adjustment[eligible].round(10)))[0]]
        else:
            k=np.lexsort((adjustment.round(10),~same,error.round(12)))[0]
        peak=int(np.argmax(diffs[k]/scale))+1
        summary.append([name,s,p,seed[k],sale[k],int(b1[0]),int(b2[0]),first[k],final[k],
                        round(olderr*100,4),round(error[k]*100,4),peak,round(diffs[k,peak-1],2),bool(passes[k]),len(seed)])
        for j in range(28):
            daily.append([name,j+1,round(ref[j],4),round(original[0,j],4),round(caps[k,j],4)])
        curves.append((name,original[0,:end]-ref[:end],caps[k,:end]-ref[:end]))
    write("购包曲线_作物对照.csv","作物 原种价 原售价 调种价 调售价 原首包日 原终包日 调首包日 调终包日 原最大偏差百分比 调最大偏差百分比 调后最差日 该日绝对偏差g 通过 组合数".split(),summary)
    write("购包曲线_逐日.csv","作物 春季日期 参照可购包资金g 原可购包资金g 调后可购包资金g".split(),daily)
    # Isolate the opening policy with all prices held at original values.
    berry=CROPS[-1]
    bridge_rows=[]
    for policy,bridge in (("留地等待",None),("延续赠种品种两轮",20)):
        cap,first,final=evaluate(berry,np.array([100]),np.array([120]),bridge)
        err=np.max(abs(cap[0,:end]-ref[:end])/scale)
        bridge_rows.append([policy,int(first[0]),int(final[0]),round(err*100,4)])
    write("购包曲线_草莓节前.csv",["原价开局","首包日","终包日","最大偏差百分比"],bridge_rows)
    for font in ("Microsoft YaHei","Noto Sans CJK SC","SimHei"):
        if any(f.name==font for f in font_manager.fontManager.ttflist):
            plt.rcParams["font.family"]=font; break
    plt.rcParams["axes.unicode_minus"]=False
    fig,axes=plt.subplots(4,2,figsize=(10,8),sharex=True,sharey=True)
    days=np.arange(1,end+1)
    for ax,(name,a,b) in zip(axes.flat,curves):
        ax.fill_between(days,-.05*scale,.05*scale,step="post",color="#daece4")
        ax.step(days,a,where="post",color="#888997",ls="--",label="原价")
        ax.step(days,b,where="post",color="#08746d",label="调价后")
        ax.axhline(0,color="#56585f",lw=.6); ax.set_title(name,fontsize=11)
    fig.suptitle("单种一种作物：每天可用于购包的资金与土豆路线相差多少？")
    axes[0,0].legend(loc="upper left",fontsize=8)
    fig.text(.015,.50,"相对土豆的资金差（g）",rotation=90,va="center")
    fig.text(.5,.016,"春季日期　·　浅绿为验收区间",ha="center")
    fig.tight_layout(rect=(.035,.035,1,.96)); fig.savefig(ROOT/"购包曲线_前后对照.png",dpi=150)
    print(day1,day2,end)
    for row in summary: print(row)


if __name__=="__main__":
    run()
