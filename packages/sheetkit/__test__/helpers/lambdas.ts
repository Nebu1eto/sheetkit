/** Lambdas that call themselves `n` times and count the calls. */
export const COUNTING_LAMBDAS = {
  Count1: 'LAMBDA(n,IF(n=0,0,1+Count1(n-1)))',
  InIferror1: 'LAMBDA(n,IFERROR(IF(n=0,0,1+InIferror1(n-1)),-1))',
  InIfna1: 'LAMBDA(n,IFNA(IF(n=0,0,NA()),1+InIfna1(n-1)))',
  InIfs1: 'LAMBDA(n,IFS(n=0,0,TRUE,1+InIfs1(n-1)))',
  InSwitch1: 'LAMBDA(n,SWITCH(n,0,0,1+InSwitch1(n-1)))',
  InChoose1: 'LAMBDA(n,CHOOSE(IF(n=0,1,2),0,1+InChoose1(n-1)))',
  InLet1: 'LAMBDA(n,LET(m,n-1,IF(n=0,0,LET(r,InLet1(m),r+1))))',
  InSum1: 'LAMBDA(n,IF(n=0,0,SUM(1,InSum1(n-1))))',
};

/** Lambdas that call themselves without an end. */
export const ENDLESS_LAMBDAS = {
  Endless1: 'LAMBDA(n,Endless1(n+1))',
  EndIferror1: 'LAMBDA(n,IFERROR(EndIferror1(n+1),0))',
  EndIfna1: 'LAMBDA(n,IFNA(NA(),EndIfna1(n+1)))',
  EndIfs1: 'LAMBDA(n,IFS(n<0,0,TRUE,EndIfs1(n+1)))',
  EndSwitch1: 'LAMBDA(n,SWITCH(n,0,0,EndSwitch1(n+1)))',
  EndChoose1: 'LAMBDA(n,CHOOSE(2,0,EndChoose1(n+1)))',
  // Calls in the functions below nest on the native stack.
  EndMap1: 'LAMBDA(n,SUM(MAP(n+1,LAMBDA(a,EndMap1(a)))))',
  EndReduce1: 'LAMBDA(n,REDUCE(n,{1,2},LAMBDA(a,b,ABS(-(1+EndReduce1(a))))))',
  EndScan1: 'LAMBDA(n,SUM(SCAN(n,{1,2},LAMBDA(a,b,EndScan1(a+b)))))',
  EndRow1: 'LAMBDA(n,SUM(BYROW({1,2},LAMBDA(r,CHOOSE(1,SWITCH(1,1,EndRow1(n+1)))))))',
  EndColumn1: 'LAMBDA(n,SUM(BYCOL({1;2},LAMBDA(c,IFERROR(IFNA(EndColumn1(n+1),0),0)))))',
  EndArray1: 'LAMBDA(n,SUM(MAKEARRAY(2,2,LAMBDA(r,c,IFS(TRUE,EndArray1(r+c))))))',
  EndOperators1: 'LAMBDA(n,SUM(MAP({1,2},LAMBDA(a,1+(2*(3-(-(4+EndOperators1(a)))))))))',
  EndLet1: 'LAMBDA(n,LET(f,LAMBDA(x,EndLet1(x+1)),SUM(MAP({1,2},f))))',
};

/** Formulas that call every lambda above without an end or more often than is calculated. */
export const TOO_DEEP_CALLS = [
  ...Object.keys(ENDLESS_LAMBDAS).map((name) => `${name}(1)`),
  ...Object.keys(COUNTING_LAMBDAS).flatMap((name) => [`${name}(5001)`, `${name}(1000000)`]),
];

/** Defines the lambdas above as names of `workbook`. */
export function defineLambdas(workbook: {
  setDefinedName(config: { name: string; value: string }): void;
}): void {
  for (const [name, value] of Object.entries({ ...COUNTING_LAMBDAS, ...ENDLESS_LAMBDAS })) {
    workbook.setDefinedName({ name, value });
  }
}
