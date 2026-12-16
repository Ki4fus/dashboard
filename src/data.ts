import type {Operation} from './analytics';
export type Point = {date: string | null; total: number | null; fxPnl: number | null; fxIssue: string | null; fixedUsdAmount: number | null; fixedIssue: string | null; row: number; issue: string | null};
export type LiquidityPoint = {date:string;value:number|null;issue:string|null;row:number;fxAmount?:number|null;fxAmountIssue?:string|null};
export type Data = {sheet: string; name: string; updated: string; operations: Operation[]; liquidity?:LiquidityPoint[]; points: Point[]};
