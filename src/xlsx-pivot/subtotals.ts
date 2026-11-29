export const excelPivotSubtotals = {
  sum: { flag: 'sumSubtotal', item: 'sum' },
  count: { flag: 'countASubtotal', item: 'countA' },
  average: { flag: 'avgSubtotal', item: 'avg' },
  max: { flag: 'maxSubtotal', item: 'max' },
  min: { flag: 'minSubtotal', item: 'min' },
  product: { flag: 'productSubtotal', item: 'product' },
  countNums: { flag: 'countSubtotal', item: 'count' },
  stdDev: { flag: 'stdDevSubtotal', item: 'stdDev' },
  stdDevp: { flag: 'stdDevPSubtotal', item: 'stdDevP' },
  var: { flag: 'varSubtotal', item: 'var' },
  varp: { flag: 'varPSubtotal', item: 'varP' },
} as const;
