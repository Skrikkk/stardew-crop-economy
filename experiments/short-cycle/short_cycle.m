function short_cycle(n)
% 261209 AMD#1. Run short_cycle(5000) in a writable project directory.
% Crop indices: parsnip, potato, cauliflower. Ordinary seeds bought at Pierre's.
if nargin < 1, n=5000; end
assert(isscalar(n) && isfinite(n) && n>=1 && fix(n)==n);
seed=[20 50 80]; price=[35 80 175]; grow=[4 6 12];
gold=.02*5+.01; silver=(1-gold)*2*gold; p=[1-silver-gold silver gold];
days=5:28; base=choices(seed,price,grow,p);
seedThreshold=nan(1,28); saleThreshold=nan(1,28);
for v=80:-1:0
    costs=seed; costs(3)=v; q=choices(costs,price,grow,p);
    win=q(:,3)>=max(q,[],2)-1e-8 & isfinite(q(:,3));
    idx=find(win' & isnan(seedThreshold)); seedThreshold(idx)=v;
end
% 500g exceeds the largest competitive short-crop continuation in these windows.
for v=175:500
    prices=price; prices(3)=v; q=choices(seed,prices,grow,p);
    win=q(:,3)>=max(q,[],2)-1e-8 & isfinite(q(:,3));
    idx=find(win' & isnan(saleThreshold)); saleThreshold(idx)=v;
    if all(isfinite(saleThreshold(5:16))), break; end
end
assert(all(isfinite(seedThreshold(5:16))) && all(isfinite(saleThreshold(5:16))));
f=fopen('short_cycle_windows.csv','w'); assert(f>=0);
fprintf(f,'sow_day,parsnip_first_g,potato_first_g,cauliflower_first_g,wait_first_g,long_regret_g,highest_seed_for_optimal,lowest_sale_for_optimal\n');
for d=days
    row=base(d,:); gap=max(row)-row(3); row(~isfinite(row))=NaN;
    if ~isfinite(gap), gap=NaN; end
    fprintf(f,'%d,%.4f,%.4f,%.4f,%.4f,%.4f,%g,%g\n',d,row,gap,seedThreshold(d),saleThreshold(d));
end
fclose(f);
% Matched twelve-day production block, then the same continuation for all arms.
% One fixed quest plot beside the 14 test plots keeps the 350g reward common.
routes={ [5 1;9 1;13 1], [5 2;11 2], [5 3] };
ev=expected(price,p);
target=2*(ev(2)-seed(2)); % two potatoes versus one cauliflower over 12 days
seedCut=min(seed(3),floor(ev(3)-target+1e-10)); saleUp=price(3);
while true
    testPrice=price; testPrice(3)=saleUp; testEv=expected(testPrice,p);
    if testEv(3)-seed(3)>=target-1e-10, break; end
    saleUp=saleUp+1;
end
rng(1209,'twister');
% Shared draws by day, tile and fish number for every strategy.
fishU=rand(n,35,28); quality=rand(n,15,28); extra=max(realmin,rand(n,15,28));
labels={'parsnip','potato','cauliflower','cauliflower_seed','cauliflower_sale','cauliflower_seed72'};
f=fopen('short_cycle_cash.csv','w'); assert(f>=0);
fprintf(f,['fish_per_day,strategy,seed_g,sale_g,first_test_receipt_day,peak_test_funding_g,' ...
    'test_block_profit_g,season_crop_sales_less_all_seeds_g,expected_bag1_day,expected_bag2_day,' ...
    'funded_share,bag2_by_28_share,paired_funded_n,both_bought_n,bag2_within_1d_paired_funded_share\n']);
mixFile=fopen('short_cycle_mix.csv','w'); assert(mixFile>=0);
fprintf(mixFile,'strategy,cauliflower_tiles,expected_bag1_day,expected_bag2_day,test_block_profit_g,paired_bag2_within_1d_share,passes_design_rule\n');
for fishCount=[5 15 25]
    [fish,counts]=fishLedger(fishU,fishCount,n);
    answers=cell(1,6);
    for j=1:6
        idx=min(j,3); sc=seed; pc=price;
        if j==4, sc(3)=seedCut; end
        if j==5, pc(3)=saleUp; end
        if j==6, sc(3)=72; end
        answers{j}=cash(routes{idx},sc,pc,grow,p,fish,counts,quality,extra);
    end
    ref=answers{2};
    if fishCount==15
        for tariff=3:6
            sc=seed; pc=price;
            if tariff==4, sc(3)=seedCut; end
            if tariff==5, pc(3)=saleUp; end
            if tariff==6, sc(3)=72; end
            for tiles=0:14
                a=cash(routes{3},sc,pc,grow,p,fish,counts,quality,extra,tiles);
                stable=mean(a.ok & ref.ok & a.bags(:,2)>0 & ref.bags(:,2)>0 & ...
                    abs(a.bags(:,2)-ref.bags(:,2))<=1);
                pass=isequal(a.expectedDays,ref.expectedDays) && stable>=.95 && a.block>=ref.block*.99;
                fprintf(mixFile,'%s,%d,%g,%g,%.4f,%.6f,%d\n',labels{tariff},tiles,a.expectedDays,a.block,stable,pass);
            end
        end
    end
    for j=1:6
        a=answers{j}; paired=a.ok & ref.ok;
        both=paired & a.bags(:,2)>0 & ref.bags(:,2)>0;
        within=sum(both & abs(a.bags(:,2)-ref.bags(:,2))<=1)/max(1,sum(paired));
        if ~any(paired), within=NaN; end
        fprintf(f,'%d,%s,%g,%g,%d,%.4f,%.4f,%.4f,%g,%g,%.6f,%.6f,%d,%d,%.6f\n', ...
            fishCount,labels{j},a.seed,a.price,a.first,a.funding,a.block,a.season, ...
            a.expectedDays,mean(a.ok),mean(a.ok & a.bags(:,2)>0),sum(paired),sum(both),within);
    end
end
fclose(f);
fclose(mixFile);
% Independent batches check the selection boundary without allocating 50k paths at once.
hits=zeros(4,3);
for batch=1:10
    rng(1209+batch,'twister');
    [fish,counts]=fishLedger(rand(n,35,28),15,n);
    quality=rand(n,15,28); extra=max(realmin,rand(n,15,28));
    ref=cash(routes{2},seed,price,grow,p,fish,counts,quality,extra);
    for j=1:4
        sc=seed; pc=price;
        if j==2, sc(3)=seedCut; end
        if j==3, pc(3)=saleUp; end
        if j==4, sc(3)=72; end
        for tiles=1:3
            a=cash(routes{3},sc,pc,grow,p,fish,counts,quality,extra,tiles);
            hits(j,tiles)=hits(j,tiles)+sum(a.ok & ref.ok & a.bags(:,2)>0 & ref.bags(:,2)>0 & abs(a.bags(:,2)-ref.bags(:,2))<=1);
        end
    end
end
f=fopen('short_cycle_boundary.csv','w'); assert(f>=0);
fprintf(f,'strategy,cauliflower_tiles,paired_trials,within_1d_count,share,wilson_low,wilson_high\n');
N=10*n; z=1.96;
for j=1:4
    for tiles=1:3
        ph=hits(j,tiles)/N; mid=(ph+z^2/(2*N))/(1+z^2/N);
        hw=z*sqrt(ph*(1-ph)/N+z^2/(4*N^2))/(1+z^2/N);
        fprintf(f,'%s,%d,%d,%d,%.6f,%.6f,%.6f\n',labels{j+2},tiles,N,hits(j,tiles),ph,mid-hw,mid+hw);
    end
end
fclose(f);
fprintf('Matched block: seed %g, sale %g. Trials per strategy: %d\n',seedCut,saleUp,n);
end

function ev=expected(price,p)
ev=floor(price(:)*[1 1.25 1.5])*p'; ev=ev'; ev(2)=ev(2)+price(2)*.2/.8;
end

function q=choices(seed,price,grow,p)
% Conditional on first action today. Same-day replanting; waiting is an action.
% Values exclude common quest, fish, cash constraints and free starter crop.
ev=expected(price,p); best=zeros(1,29); q=-inf(28,4);
for d=28:-1:5
    q(d,4)=best(d+1);
    for i=1:3
        h=d+grow(i);
        if h<=28, q(d,i)=ev(i)-seed(i)+best(h); end
    end
    best(d)=max(q(d,:));
end
end

function a=cash(block,seed,price,grow,p,fish,counts,quality,extra,flowerTiles)
n=size(fish,1)-1; sold=zeros(n+1,28); minSold=zeros(1,28);
cost=zeros(1,28); testCost=cost; testSales=cost;
task=zeros(1,28); task([5 11 19])=[100 250 350]; closed=[3 10 13 17 24];
ev=expected(price,p);
for tile=1:15
    if tile<=14
        chosen=block;
        if nargin==10 && tile>flowerTiles, chosen=[5 2;11 2]; end
        seq=[1 1;chosen;17 2;23 1];
    else
        seq=[1 1;5 3;17 2;23 1];
    end
    for j=1:size(seq,1)
        d=seq(j,1); i=seq(j,2); h=d+grow(i);
        inBlock=tile<=14 && j>1 && d<17;
        buy=d;
        while any(buy==closed), buy=buy-1; end
        if j>1
            cost(buy)=cost(buy)+seed(i);
            if inBlock, testCost(buy)=testCost(buy)+seed(i); end
        end
        if tile==15 && d==5, continue; end % harvest on 17; deliver on 19
        u=quality(:,tile,h); v=floor(price(i)*[1 1.25 1.5]);
        value=v(1)+(u<p(2)+p(3))*(v(2)-v(1))+(u<p(3))*(v(3)-v(2));
        if i==2, value=value+price(i)*floor(log(extra(:,tile,h))/log(.2)); end
        sold(:,h)=sold(:,h)+[value;ev(i)]; minSold(h)=minSold(h)+v(1);
        if inBlock, testSales(h+1)=testSales(h+1)+ev(i); end
    end
end
g=[0 30*counts(1:27)+minSold(1:27)]+task-cost;
reserve=zeros(1,28);
for d=27:-1:1, reserve(d)=max(0,reserve(d+1)-g(d+1)); end
wallet=500*ones(n+1,1); bags=zeros(n+1,2); ok=true(n+1,1);
fees=[2000 10000];
for d=1:28
    if d>1, wallet=wallet+fish(:,d-1)+sold(:,d-1); end
    wallet=wallet+task(d)-cost(d);
    ok=ok & wallet>=-1e-8;
    if ~any(d==closed)
        for b=1:2
            can=ok & bags(:,b)==0 & wallet>=fees(b)+reserve(d);
            if b==2, can=can & bags(:,1)>0; end
            wallet(can)=wallet(can)-fees(b); bags(can,b)=d;
        end
    end
end
i=block(1,2); a.seed=seed(i); a.price=price(i);
a.first=find(testSales>0,1); a.funding=max([0,-cumsum(testSales-testCost)]);
a.block=sum(testSales-testCost); a.season=sum(sold(end,:))-sum(cost);
a.ok=ok(1:n); a.bags=bags(1:n,:); a.expectedDays=bags(end,:);
if ~ok(end), a.expectedDays=[NaN NaN]; end
end

function [fish,counts]=fishLedger(fishU,fishCount,n)
    counts=[0 repmat(fishCount,1,27)]; counts([13 24])=0;
    % Redistribute each festival's quota exactly over the preceding three days.
    for k=1:fishCount
        j=mod(k-1,3); counts([10 21]+j)=counts([10 21]+j)+1;
    end
    assert(sum(counts)==27*fishCount);
    fish=zeros(n+1,28);
    for d=2:28
        u=fishU(:,1:counts(d),d);
        fish(1:n,d)=sum(30+20*(u>=.32)+25*(u>=.62)+25*(u>=.84),2);
        fish(end,d)=counts(d)*57.1;
    end
end
