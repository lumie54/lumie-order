function TEST(code, yt){
  // 가짜 시트로 실제 서버 코드를 그대로 돌려봄 (진짜 시트는 안 건드림)
  const mk=(name,data)=>({name,data,getLastRow(){return this.data.length},getLastColumn(){return Math.max(1,...this.data.map(r=>r.length))},getName(){return name},
    getRange(r,c,n,m){const S=this;n=n||1;m=m||1;const cell=(i,j)=>{const v=(S.data[r-1+i]||[])[c-1+j];return v==null?"":v};
      const o={getDisplayValues:()=>Array.from({length:n},(_,i)=>Array.from({length:m},(_,j)=>String(cell(i,j)))),getValues:()=>o.getDisplayValues(),getDisplayValue:()=>String(cell(0,0)),
        setNumberFormat:()=>o,setFontWeight:()=>o,setBackground:()=>o,setValue:v=>{while(S.data.length<r)S.data.push([]);S.data[r-1][c-1]=v;return o},
        setValues:a=>{a.forEach((row,i)=>{while(S.data.length<r+i)S.data.push([]);row.forEach((v,j)=>S.data[r-1+i][c-1+j]=v)});return o}};return o},
    getDataRange(){return this.getRange(1,1,this.getLastRow(),this.getLastColumn())},
    deleteRow(r){this.data.splice(r-1,1)},appendRow(a){this.data.push(a.slice())},setFrozenRows(){},setColumnWidth(){}});
  const OH=["주문시각","닉네임","수령인","연락처","우편번호","주소","배송메모","요청사항","주문내역","상품금액","배송비","총입금금액","입금확인","약관동의","결제방법","주문번호","결제URL","카드부가세"];
  const T={}; const cat=[["코드","상품명","색상","사이즈","가격","재고","판매상태"]];
  const add=(c,n,o,z,p,q)=>cat.push([c,n,o,z,String(p),q,""]);
  add("1","컴포트 우드솔 롱부츠","블랙","225",59000,"1");add("1","컴포트 우드솔 롱부츠","블랙","230",59000,"0");add("1","컴포트 우드솔 롱부츠","블랙","235",59000,"4");
  add("7","소가죽 폴라리스 앵클부츠","브라운 12일발송","240",69000,"2");add("50","옛날상품","블랙,화이트","FREE",10000,"");add("51","색상재고","블랙","M,L",10000,"3");
  T["댓글상품"]=mk("댓글상품",cat);T["댓글주문"]=mk("댓글주문",[["ID","시각","닉네임","상품코드","상품명","색상","사이즈","수량","단가","주문번호","상태","메모"]]);T["주문접수"]=mk("주문접수",[OH]);
  const ss={getSheetByName:n=>T[n]||null,insertSheet:n=>(T[n]=mk(n,[])),getSheets:()=>Object.values(T)};
  const mem={};const cache={get:k=>k in mem?mem[k]:null,put:(k,v)=>{mem[k]=v},remove:k=>{delete mem[k]},removeAll:a=>a.forEach(k=>delete mem[k])};
  const lock={waitLock(){},tryLock:()=>true,releaseLock(){}};
  const env={SpreadsheetApp:{getActive:()=>ss,getActiveSpreadsheet:()=>ss,flush(){}},CacheService:{getScriptCache:()=>cache},LockService:{getScriptLock:()=>lock},
    Utilities:{formatDate:(d,t,f)=>f==="yyMMdd"?"270102":"2027-01-02 14:00:00"},ContentService:{createTextOutput:s=>({s,setMimeType(){return this}}),MimeType:{JSON:1}},
    PropertiesService:{getScriptProperties:()=>({getProperty:()=>null,setProperty(){},getProperties:()=>({})})},UrlFetchApp:{},Logger:{log(){}},ScriptApp:{},DriveApp:{},Session:{},HtmlService:{}};
  const F=new Function(...Object.keys(env),code+"\n"+yt+"\nreturn {cmtCatalog_,cmtAdd_,cmtCancel_,cmtClaim_,ylcProd_,doPost,cmtOverCheck_,cmtParseUnits_,ORDER_SHEET};")(...Object.values(env));
  const out=[];const left=(c,o,z)=>{const r=F.cmtCatalog_().rows.find(x=>x.code===c&&x.color===o&&x.sizes.includes(z));return r?r.stock:"없음"};
  const ck=(t,a,b)=>out.push((JSON.stringify(a)===JSON.stringify(b)?"OK ":"FAIL ")+t+" = "+JSON.stringify(a)+(JSON.stringify(a)===JSON.stringify(b)?"":" (기대 "+JSON.stringify(b)+")"));
  const A=(nick,code,name,color,size,qty)=>F.cmtAdd_({nick,code,name,color,size,qty:qty||1,price:59000});
  const N1="컴포트 우드솔 롱부츠";
  ck("처음",[left("1","블랙","225"),left("1","블랙","230"),left("1","블랙","235"),left("50","화이트","FREE")],[1,0,4,null]);
  const a=A("가","1",N1,"블랙","225");ck("첫 주문",a.ok,true);ck("225 남음",left("1","블랙","225"),0);
  const b=A("나","1",N1,"블랙","225");ck("두번째 막힘",[b.ok,b.soldout,b.msg],[false,true,"방금 품절됐어요"]);
  ck("원래 0 막힘",A("나","1",N1,"블랙","230").soldout,true);ck("235 5개 막힘",A("나","1",N1,"블랙","235",5).msg,"4개만 남았어요");ck("재고없는 상품 통과",A("나","50","옛날상품","블랙","FREE",9).ok,true);
  F.cmtCancel_({id:a.item.id});ck("취소하면 돌아옴",left("1","블랙","225"),1);
  ck("다른 사람 구매",A("다","1",N1,"블랙","225").ok,true);ck("되살리기 막힘",F.cmtCancel_({id:a.item.id,undo:"1"}).ok,false);
  const post=(items,req,oid,replace,pay)=>{const d={time:"t",nick:"라",name:"라",phone:"010",zip:"1",addr:"주소",memo:"",req,items,goods:1,ship:0,total:1,agree:"",pay:pay||"계좌이체",oid,replace:replace||""};F.doPost({postData:{contents:JSON.stringify(d)}});const o=T["주문접수"].data;return o[o.length-1][7]};
  ck("직접담기 정상",post("[직접추가] 1 "+N1+"(블랙/235)x3","[댓글주문][직접추가 확인필요]","L1"),"[댓글주문][직접추가 확인필요]");ck("235 남음",left("1","블랙","235"),1);
  out.push("초과표시: "+post("[직접추가] 1 "+N1+"(블랙/235)x2","[댓글주문][직접추가 확인필요]","L2"));ck("235 음수",left("1","블랙","235"),-1);
  ck("음수면 매니저 막힘",A("마","1",N1,"블랙","235").soldout,true);
  T["주문접수"].data.find(r=>r[15]==="L2")[12]="취소";cache.remove("cmt_cat");ck("주문접수 취소 반영",left("1","블랙","235"),1);
  const m=A("바","7","소가죽 폴라리스 앵클부츠","브라운 12일발송","240");const cl=F.cmtClaim_({nick:"바",oid:"L3",ids:m.item.id});post(cl.items,"[댓글주문]","L3");ck("매니저분 이중차감 안함",left("7","브라운 12일발송","240"),1);
  T["주문접수"].data.find(r=>r[15]==="L3")[12]="취소";cache.remove("cmt_cat");ck("결제 주문 취소 반영",left("7","브라운 12일발송","240"),2);
  post("[직접추가] 7 소가죽 폴라리스 앵클부츠(브라운 12일발송/240)x1","[직접추가]","L4","","카드");post("[직접추가] 7 소가죽 폴라리스 앵클부츠(브라운 12일발송/240)x1","[직접추가]","L5","L4","카드");ck("카드 대체 이중차감 안함",left("7","브라운 12일발송","240"),1);
  ck("낱장 등록",F.ylcProd_({code:"101",name:"",price:"39000",colors:"블랙",sizes:"235,240",each:"1"}).ok,true);ck("낱장 각1",[left("101","블랙","235"),left("101","블랙","240")],[1,1]);
  ck("낱장 첫주문",A("사","101","상품","블랙","235").ok,true);ck("낱장 둘째 막힘",A("아","101","상품","블랙","235").soldout,true);ck("낱장 240은 남음",left("101","블랙","240"),1);
  ck("낱장 이름수정",F.ylcProd_({code:"101",name:"롱부츠",price:"49000",colors:"블랙",sizes:"235,240",each:"1",overwrite:"1"}).ok,true);ck("수정 뒤에도 품절",left("101","블랙","235"),0);
  ck("재고상품 덮어쓰기 막힘",F.ylcProd_({code:"1",name:N1,price:"39000",colors:"블랙",sizes:"225",overwrite:"1"}).ok,false);ck("일반상품 덮어쓰기 됨",F.ylcProd_({code:"50",name:"옛날상품",price:"9000",colors:"블랙",sizes:"",overwrite:"1"}).ok,true);
  ck("색상재고 M+L 합산",[A("자","51","색상재고","블랙","M",2).ok,left("51","블랙","L"),A("자","51","색상재고","블랙","L",2).soldout],[true,1,true]);
  ck("다른 방송 같은번호 무관",(post("10번 라인청바지(27)x1, 1번 타이블라우스(블랙/FREE)x1","[1/1방송 추가주문서]","T1"),left("1","블랙","225")),0);
  ck("신발 주문서 저장",post("1번 타이블라우스(블랙)x2 [추가주문]","","L9"),"");
  return out;
}
