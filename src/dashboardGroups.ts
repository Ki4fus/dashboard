type CardGroup = {id:string;title:string;cards:string[]};
export type DashboardGroup = CardGroup & {subgroups?:CardGroup[]};

const periodSubgroups = [
 {id:'period-deals',title:'Deals',cards:['total-period','fixed-period','total-fx-period','total-combined-period']},
 {id:'period-liquidity',title:'Liquidity',cards:['total-liq-period','total-liq-amount-period']},
];
const performanceSubgroups = [
 {id:'performance-deals',title:'Deals',cards:['total-average','fixed-average','total-margin-average']},
 {id:'performance-liquidity',title:'Liquidity',cards:['total-liq-average','total-liq-amount-average','total-liq-margin-average']},
];
// Stable card IDs keep grouping independent of user-defined display names.
export const dashboardGroups:DashboardGroup[] = [
 {id:'today-pnl',title:"Today's deals",cards:['fixed-today','total-combined-today','total-latest','total-fx-today']},
 {id:'today-liq',title:"Today's liquidity",cards:['total-liq-amount-today','total-liq-today']},
 {id:'period',title:'Period totals',cards:periodSubgroups.flatMap(group=>group.cards),subgroups:periodSubgroups},
 {id:'performance',title:'Daily performance',cards:performanceSubgroups.flatMap(group=>group.cards),subgroups:performanceSubgroups},
 {id:'rates',title:'Exchange rates',cards:['rate-today','rate-period','rate-change']},
];
