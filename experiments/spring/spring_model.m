function out = spring_model(n, observed)
% 261207 AMD#1. Base MATLAB. Run: r = spring_model(5000);
% Optional observed 28-by-6 numeric matrix, one row per day:
% fish count, fish shipping value, crop shipping value, quest cash received,
% seed expenditure, end-of-day wallet. NaN means unavailable.
if nargin < 1, n = 5000; end
if nargin < 2, observed = []; end
assert(isscalar(n) && isfinite(n) && n>=1 && n==floor(n));
% Columns: seed price, grow days, regrow days, base sale, extra-roll chance.
c = [50 6 0 80 .2; 20 4 0 35 0; 70 6 0 110 0; 80 12 0 175 0;
     60 10 3 40 0; 20 6 0 30 0; 30 7 0 50 0; 100 8 4 120 .02];
names = {'Potato','Parsnip','Kale','Cauliflower','Green bean','Tulip','Blue jazz','Strawberry'};
% Mountain-lake spring catch frequency from Shoukry's three playthroughs.
price = [30 50 75 100]; p = [.32 .30 .22 .16];
old = [6 4 3 2]/15;
other = [237 240 185 118]; other = other/sum(other);
% Independent spring 3 quality counts (four shared species only).
qualityCounts = [0 2 8 8;0 1 10 6;0 0 5 7;0 3 2 0];
qualityPrice = floor(price(:)*[1 1.25 1.5 2]);
out.fishPer15 = 15*[old*price';p*price';other*price'; ...
    sum(sum(qualityCounts.*qualityPrice))/sum(qualityCounts(:))];
fprintf('15 fish, old / spring lake / independent mix / observed quality: ');
fprintf('%.2f ',out.fishPer15); fprintf('\n');
gold = .02*5+.01; silver = (1-gold)*min(.75,2*gold);
prob = [1-gold-silver,silver,gold];
counts = [0 repmat(15,1,27)]; counts([13 24])=0;
counts([10:12 21:23])=20; assert(sum(counts)==405);
rng(1207,'twister');
fish = zeros(n,28);
for d=2:28
    u=rand(n,counts(d)); values=price(1)*ones(size(u));
    for i=1:3
        values=values+(price(i+1)-price(i))*(u>=sum(p(1:i)));
    end
    fish(:,d)=sum(values,2);
end
scenarios={'Original','Seed63','Sale116'};
for s=1:3
    crop=c;
    if s==2, crop(3,1)=63; end
    if s==3, crop(3,4)=116; end
    ev=floor(crop(:,4)*[1 1.25 1.5])*prob'+crop(:,4).*crop(:,5)./(1-crop(:,5));
    general=bestRoute(crop,ev,false);
    quest=bestRoute(crop,ev,true);
    % One donated cauliflower at most across all plots.
    if routeValue(quest,crop,ev)<=routeValue(general,crop,ev), quest=general; end
    routes=repmat({general},15,1); routes{15}=quest;
    [out.(scenarios{s}), ledger]=evaluate(routes,crop,prob,fish,counts,p*price',n);
    out.(scenarios{s}).routes=routes;
    out.(scenarios{s}).names=names;
    if s==1
        baseRoutes=routes; out.dailyColumns={'fishCount','fishValue','cropValue','quest','seeds','wallet'};
        out.daily=ledger;
        % Open-loop comparison with a real run following the same actions.
        if ~isempty(observed)
            assert(isequal(size(observed),[28 6]),'Expected 28 days x 6 columns');
            for k=1:6
                valid=isfinite(observed(:,k)); out.observationDays(k)=sum(valid);
                if any(valid)
                    out.observedMAE(k)=mean(abs(observed(valid,k)-ledger(valid,k)));
                else
                    out.observedMAE(k)=NaN;
                end
            end
        end
    end
    % Counterfactual: substitute seven potatoes in the baseline rotation.
    mix=baseRoutes;
    for tile=1:7
        idx=find(mix{tile}(:,2)==1,1);
        assert(~isempty(idx),'Baseline contains no potato to substitute');
        mix{tile}(idx,2)=3;
    end
    out.([scenarios{s} 'Mix'])=evaluate(mix,crop,prob,fish,counts,p*price',n);
    % Select the most diverse paired mix preserving BOTH deterministic purchase
    % dates and at least 99% of the same tariff's optimum net receipts.
    bestDiversity=-Inf;
    for tiles=0:7
        candidate=baseRoutes;
        candidate(1:tiles)=mix(1:tiles);
        for latePurchase=0:1
            if latePurchase
            % For these tied 4+6 day rotations, buy the expensive seed later.
            for t=1:15
                rr=candidate{t};
                if size(rr,1)>=2 && any(rr(1,2)==[1 3]) && rr(2,2)==2 && rr(1,1)==5
                    rr(1:2,:)=[5 2 9 0;9 rr(1,2) 15 0];
                    candidate{t}=rr;
                end
            end
        end
        trial=evaluate(candidate,crop,prob,fish,counts,p*price',n);
        if isequal(trial.expectedDays,out.Original.expectedDays) && ...
           trial.profit>=.99*out.(scenarios{s}).profit && trial.effectiveCrops>bestDiversity+1e-10
            bestDiversity=trial.effectiveCrops; trial.kaleTiles=tiles; trial.routes=candidate; trial.latePurchase=latePurchase;
            trial.sameBothDays=mean(trial.bag1Days==out.Original.bag1Days & ...
                                      trial.bag2Days==out.Original.bag2Days);
            out.([scenarios{s} 'Window'])=trial;
        end
        end
    end
    for fld={scenarios{s},[scenarios{s} 'Mix']}
        v=out.(fld{1});
        fprintf('%-14s profit %.2f MC %.2f, bags %g/%g, bag2 P10/50/90 %g/%g/%g, effective crops %.2f\n',...
          fld{1},v.profit,v.sampleProfit,v.expectedDays,v.bag2Quantiles,v.effectiveCrops);
    end
end
end

function route=bestRoute(c,ev,allowQuest)
% State: next free day and whether a one-time delivery is available.
value=zeros(29,2); path=cell(29,2);
for day=28:-1:5
    for state=1:2
        best=-Inf; chosen=[];
        for i=1:size(c,1)
            if i==8 && day<13, continue; end
            first=day+c(i,2); step=c(i,3);
            if step==0, step=29; end
            for last=first:step:28
                qty=1+(last-first)/step;
                for donate=0:double(allowQuest && state==2 && i==4)
                    next=state-donate;
                    total=qty*ev(i)-c(i,1)+donate*(350-ev(i))+value(last,next);
                    if total>best+1e-8
                        best=total; chosen=[day i last donate;path{last,next}];
                    end
                end
            end
        end
        if value(day+1,state)>best+1e-8
            best=value(day+1,state); chosen=path{day+1,state};
        end
        value(day,state)=best; path{day,state}=chosen;
    end
end
route=path{5,1+allowQuest};
end

function total=routeValue(r,c,ev)
total=0;
for j=1:size(r,1)
    i=r(j,2); harvests=1+(r(j,3)-r(j,1)-c(i,2))/max(1,c(i,3));
    total=total+harvests*ev(i)-c(i,1)+r(j,4)*(350-ev(i));
end
end

function [result,ledger]=evaluate(routes,c,prob,fish,counts,fishMean,n)
% Rows are independent simulated springs; columns are game days.
% Common fish, quality and extra-yield uniforms for paired policy comparisons.
rng(20261207,'twister');
sold=zeros(n,28); expected=zeros(1,28); minSold=zeros(1,28);
seed=zeros(1,28); task=zeros(1,28); task([5 11])=[100 250];
areas=zeros(1,size(c,1)); closed=[3 10 13 17 24];
for tile=1:numel(routes)
    r=[1 2 5 0;routes{tile}];
    for j=1:size(r,1)
        day=r(j,1); i=r(j,2); last=r(j,3); buy=day;
        if i==8
            buy=13;
        else
            while any(buy==closed), buy=buy-1; end
        end
        if j>1, seed(buy)=seed(buy)+c(i,1); end
        areas(i)=areas(i)+last-day;
        step=c(i,3); if step==0, step=29; end
        for h=day+c(i,2):step:last
            u=rand(n,1); extraU=max(realmin,rand(n,1));
            if r(j,4)
                t=max(19,h); task(t)=task(t)+350; continue;
            end
            prices=floor(c(i,4)*[1 1.25 1.5]);
            val=prices(1)+(u<prob(2)+prob(3))*(prices(2)-prices(1))+(u<prob(3))*(prices(3)-prices(2));
            q=c(i,5);
            if q>0, val=val+c(i,4)*floor(log(extraU)/log(q)); end
            sold(:,h)=sold(:,h)+val;
            expected(h)=expected(h)+prices*prob'+c(i,4)*q/(1-q);
            minSold(h)=minSold(h)+prices(1);
        end
    end
end
% Reserve tomorrow's scheduled seeds against guaranteed minimum receipts.
guaranteed=[0 30*counts(1:27)+minSold(1:27)]+task-seed;
reserve=zeros(1,28);
for d=27:-1:1, reserve(d)=max(0,reserve(d+1)-guaranteed(d+1)); end
receipts=[fish+sold;counts*fishMean+expected];
funds=500*ones(n+1,1); bags=zeros(n+1,2); wallet=zeros(28,1);
for d=1:28
    if d>1, funds=funds+receipts(:,d-1); end
    funds=funds+task(d)-seed(d);
    assert(all(funds>=-1e-7),'Plan has an unfunded seed order.');
    if ~any(d==closed)
        costs=[2000 10000];
        for b=1:2
            can=bags(:,b)==0 & funds>=costs(b)+reserve(d);
            if b==2, can=can & bags(:,1)>0; end
            funds(can)=funds(can)-costs(b); bags(can,b)=d;
        end
    end
    wallet(d)=funds(end);
end
profit=sum(receipts,2)+sum(task)-sum(seed);
result.profit=profit(end); result.sampleProfit=mean(profit(1:n));
result.expectedDays=bags(end,:); result.bag2Success=mean(bags(1:n,2)>0);
days=bags(1:n,2); days(days==0)=Inf; days=sort(days);
result.bag2Quantiles=days(max(1,ceil(n*[.1 .5 .9])))';
result.bag2Days=bags(1:n,2); result.bag1Days=bags(1:n,1);
result.effectiveCrops=sum(areas)^2/sum(areas.^2);
ledger=[counts' counts'*fishMean expected' task' seed' wallet];
end




