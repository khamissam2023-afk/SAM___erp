/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

export interface FinancialData {
  sales: number[];
  expenses: number[];
}

export interface ProfitAnalysis {
  profit: number;
  status: "ربح" | "خسارة";
}

/**
 * Analyzes profit based on sales and expenses data.
 */
export function analyzeProfit(data: FinancialData): ProfitAnalysis {
  const totalSales = data.sales.reduce((a, b) => a + b, 0);
  const totalExpenses = data.expenses.reduce((a, b) => a + b, 0);
  const profit = totalSales - totalExpenses;

  return {
    profit,
    status: totalSales > totalExpenses ? "ربح" : "خسارة"
  };
}
