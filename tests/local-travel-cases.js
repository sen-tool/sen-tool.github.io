async () => {
  const results = [];
  async function test(name, body) {
    try { const result = await body(); results.push({name, pass:true, result}); }
    catch (e) { results.push({name, pass:false, error:e.message}); }
  }
  function equal(actual, expected) {
    if (JSON.stringify(actual) !== JSON.stringify(expected))
      throw Error(JSON.stringify({actual, expected}));
  }
  const meta = {year:'2026',month:12,dept:'시험부'};
  const normal = [[3,3,10000],[7,7,20000]];
  function prepare(items, rates, roster) {
    TPL = null;
    const date = d => '2026-12-'+String(d).padStart(2,'0');
    const grid = [['여비번호','출장자','시작일자','종료일자','지급액'],
      ...items.map(([from,to,amt,name='가상인'],i)=>[i+1,name,date(from),date(to),amt])];
    T1 = readTarget(grid);
    TIER = rates || detectTier(T1.trips);
    return build(T1,roster,0);
  }
  async function check(wb, expectedMessages=[]) {
    const result = await verifyBook(await wb.xlsx.writeBuffer());
    const messages = [...result.bad.flatMap(b=>b.msg),...result.probs];
    if (!expectedMessages.length) equal(messages,[]);
    for (const pattern of expectedMessages)
      if (!messages.some(msg=>pattern.test(msg))) throw Error(JSON.stringify(result));
    return result;
  }
  const single = (n,amount) => Array.from({length:n},()=>[3,3,amount]);
  for (const [name,items,rates,half,full] of [
    ['정상 서로 다른 날짜',normal,null,[3],[7]],
    ['저단가 2건',single(2,10000),null,[],[3]],
    ['감액 단가 2건',single(2,5000),null,[],[3]],
    ['저단가 3건',single(3,10000),null,[3],[3]],
    ['저단가 4건',single(4,10000),null,[],[3,3]],
    ['같은 날 저단가 2건과 고단가 1건',[...single(2,10000),[3,3,20000]],null,[],[3,3]],
    ['2배가 아닌 단가',[...single(2,10000),[7,7,15000]],null,[3,3],[7]],
    ['여러 날 양끝 고단가',[[3,5,50000]],{lo:10000,hi:20000},[4],[3,5]],
    ['여러 날 중간일과 단일 출장 중복',[[3,5,50000],[4,4,10000]],{lo:10000,hi:20000},[],[3,4,5]]
  ]) await test(name, async()=>{
    const rows = prepare(items,rates);
    equal([rows[0].half,rows[0].full],[half,full]);
    return check(makeWorkbook(rows,meta));
  });
  async function mutate(name, change, expected, items=normal, rates=null, roster=null) {
    await test(name,async()=>{
      const wb=makeWorkbook(prepare(items,rates,roster),meta);
      change(wb.getWorksheet('일반여비'));
      return check(wb,expected);
    });
  }
  await mutate('3일·7일 단가 교환',ws=>{
    ws.getCell('D5').value=7; ws.getCell('W5').value=3;
  },[/3일 단가/,/7일 단가/]);
  await mutate('여러 날 배분 날짜 교환',ws=>{
    ws.getCell('D5').value=3; ws.getCell('W5').value=4;
  },[/3일 단가/,/4일 단가/],[[3,5,50000]],{lo:10000,hi:20000});
  await mutate('동명이인 명단 두 줄',()=>{},[/동명이인/],normal,null,
    [1,2].map(no=>({no,name:'가상인',rank:'시험직'})));
  for (const [name,formula,expected] of [
    ['수식 항 순서·절대참조','20000*$AT$5+$V5*10000',[]],
    ['식 전체 괄호','(V5*10000+AT5*20000)',[]],
    ['다른 행 참조','V6*10000+AT6*20000',[/수식/]],
    ['추가 상수','V5*10000+AT5*20000+1',[/수식/]],
    ['감산 연산','V5*10000-AT5*20000',[/수식/]],
    ['배율 뒤바뀜','V5*20000+AT5*10000',[/수식/]],
    ['지원 밖 수식','IF(V5>0,30000,0)',[/수식/]]
  ]) await mutate(name,ws=>{ws.getCell('AU5').value={formula};},expected);
  await test('서로 다른 사람의 같은 날',async()=>{
    const rows=prepare([[3,3,10000,'가상가'],[3,3,10000,'가상나']]);
    equal(rows.map(r=>[r.half,r.full]),[[[3],[]],[[3],[]]]);
    return check(makeWorkbook(rows,meta));
  });
  await mutate('지난달 단가 머리글 잔존',ws=>{
    ws.getCell('D3').value='5,000원'; ws.getCell('W3').value='10,000원';
  },[/머리글 단가/]);
  await mutate('병합 전 배치로 다시 펼침',ws=>{
    ws.getCell('W5').value=null; ws.getCell('D5').value=3; ws.getCell('E5').value=3;
  },[/대상목록에 없는 날짜/],single(2,10000));
  await mutate('출장 날짜 누락',ws=>{ws.getCell('D5').value=null;},[/없는 출장일/,/지급액/]);
  await mutate('구간 수식 밖 날짜',ws=>{ws.getCell('V5').value={formula:'COUNT(E5:U5)'};},[/세지 않는/]);
  // 단가로 나눠지지 않는 금액: 가까운 단가로 넣고 차액을 지급액 수식 끝 「+(차액)」으로 반영
  for (const [name,items,half,full,adj] of [
    ['여러 날 배분 불가능 → 차액',[[3,5,43000]],[4,5],[3],3000],
    ['하루 감액 금액 → 차액',[[3,3,10000],[7,7,20000],[9,9,6000]],[3,9],[7],-4000],
    ['하루 가산 금액 → 차액',[[3,3,10000],[7,7,20000],[9,9,17000]],[3],[7,9],-3000]
  ]) await test(name, async()=>{
    const rows = prepare(items,{lo:10000,hi:20000});
    equal([rows[0].half,rows[0].full,rows[0].adj],[half,full,adj]);
    const wb = makeWorkbook(rows,meta);
    equal(wb.getWorksheet('일반여비').getCell('AU5').formula,'(V5*10000)+(AT5*20000)+('+adj+')');
    return check(wb);
  });
  await mutate('차액 수식 틀림',ws=>{ws.getCell('AU5').value={formula:'(V5*10000)+(AT5*20000)+(1000)'};},[/지급액/],[[3,5,43000]],{lo:10000,hi:20000});
  await test('직급별 단가 (8,000/4,000 · 6,000/3,000)', async()=>{
    TPL = null;
    const date = d => '2026-12-'+String(d).padStart(2,'0');
    const items = [['가상가','주무관(7급)',3,8000],['가상가','주무관(7급)',4,4000],['가상나','주무관(8급)',3,6000],['가상나','주무관(8급)',5,3000],['가상다','주무관(8급)',7,6000]];
    T1 = readTarget([['여비번호','출장자','직위','시작일자','종료일자','지급액'], ...items.map(([n,r,d,a],i)=>[i+1,n,r,date(d),date(d),a])]);
    TIER = detectTier(T1.trips);
    const rows = build(T1,null,0);
    equal([TIER.lo,TIER.hi],[3000,6000]);   // 출장일이 많은 쪽이 대표 단가
    equal(rows.map(r=>[r.name,r.lo,r.hi]),[['가상가',4000,8000],['가상나',3000,6000],['가상다',3000,6000]]);
    equal(GROUPS.map(g=>g.label),['8급','7급']);
    const wb = makeWorkbook(rows,meta), ws = wb.getWorksheet('일반여비');
    equal([ws.getCell('AU5').formula,ws.getCell('AV5').value],['(V5*4000)+(AT5*8000)','단가 8,000/4,000원 (7급)']);
    equal(ws.getCell('D3').value,'4시간 미만 또는 공용차량 이용시(8급 3,000원 · 7급 4,000원/출장일)');
    equal(XLSX.utils.sheet_to_json(XLSX.read(new Uint8Array(await wb.xlsx.writeBuffer()),{type:'array'}).Sheets['일반여비'],{header:1})[8][0],'※ 직급별 단가 ① 8급 가상나, 가상다 (2명) : 4시간 이상 6,000원 / 4시간 미만(공용차량) 3,000원');
    await check(wb);
    ws.getCell('AU5').value={formula:'(V5*3000)+(AT5*6000)'};   // 7급 사람을 8급 단가로 계산하면 검산이 잡아야 함
    return check(wb,[/수식/]);
  });
  await test('출장구분으로 10,000원이 어느 단가인지 가림', async()=>{
    TPL = null;
    const date = d => '2026-12-'+String(d).padStart(2,'0');
    const U='관내(4시간미만)', O='관내(4시간이상)';
    const items = [['갑',O,3,20000],['갑',U,4,10000],['을',O,3,20000],['병',U,5,10000],['병',U,8,10000],
      ['정',O,3,10000],['정',U,4,5000],['무',O,3,10000],['무',U,6,5000],['기',O,3,10000],['기',U,9,5000],['경',O,7,10000]];
    T1 = readTarget([['여비번호','출장구분','출장자','시작일자','종료일자','지급액'], ...items.map(([n,k,d,a],i)=>[i+1,k,n,date(d),date(d),a])]);
    TIER = detectTier(T1.trips);
    const rows = build(T1,null,0);
    const by = Object.fromEntries(rows.map(r=>[r.name,r.hi+'/'+r.lo]));
    equal([by['갑'],by['을'],by['병'],by['정'],by['무'],by['기'],by['경']],
      ['20000/10000','20000/10000','20000/10000','10000/5000','10000/5000','10000/5000','10000/5000']);
    equal(GROUPS.map(g=>[g.label,g.names.length]),[['',4],['',3]]);
    const wb = makeWorkbook(rows,meta), ws = wb.getWorksheet('일반여비');
    equal(ws.getCell('W3').value,'4시간 이상(10,000원 · 20,000원/출장일)');
    equal(rows.filter(r=>r.name==='병').map(r=>noteOf(r)),['단가 20,000/10,000원']);
    return check(wb);
  });
  await test('지난달 차액이 남은 양식 → 이번 달 정상 금액', async()=>{
    const old=makeWorkbook(prepare([[3,3,10000],[9,9,6000]],{lo:10000,hi:20000}),{...meta,month:11});
    const bytes=await old.xlsx.writeBuffer();
    const layout=readLayout(XLSX.read(new Uint8Array(bytes),{type:'array'}));
    const rows=prepare([[3,3,10000],[7,7,20000]],null,layout.roster);
    TPL=layout;
    const wb=await fillTemplate(bytes,rows,layout,meta);
    const main=wb.getWorksheet(layout.sheet);
    equal([main.getCell('AU5').formula,main.getCell('AV5').value],['(V5*10000)+(AT5*20000)',null]);
    return check(wb);
  });
  for (const [from,to] of [[[5000,10000],[10000,20000]],[[10000,20000],[5000,10000]]])
    await test('지난달 양식 '+from.join('/')+' → '+to.join('/'), async()=>{
      function items(rates){return [[3,3,rates[0]],[7,7,rates[1]]];}
      const old=makeWorkbook(prepare(items(from)),{...meta,month:11});
      const bytes=await old.xlsx.writeBuffer();
      const layout=readLayout(XLSX.read(new Uint8Array(bytes),{type:'array'}));
      equal([layout.tLo,layout.tHi],from);
      const rows=prepare(items(to),null,layout.roster);
      equal([TIER.lo,TIER.hi],to);
      TPL=layout;
      const wb=await fillTemplate(bytes,rows,layout,meta);
      const main=wb.getWorksheet(layout.sheet), summary=wb.worksheets[1];
      equal([summary.getCell('D4').value,summary.getCell('F4').value],to);
      const current=readLayout(XLSX.read(new Uint8Array(await wb.xlsx.writeBuffer()),{type:'array'}),layout.sheet);
      equal([current.tLo,current.tHi],to);
      equal(main.getCell('AU5').formula,'(V5*'+to[0]+')+(AT5*'+to[1]+')');
      return check(wb);
    });
  return results;
}
