export interface Template {
  slug: string;
  title: string;
  summary: string;
  description: string;
  category: string;
  difficulty: 'Beginner' | 'Intermediate' | 'Advanced';
  sheets: number;
  formulas: string[];
  file: string;
}

/**
 * Templates are defined here rather than in MDX because they carry no long-form
 * body — they are a card, a description and a download. If they ever grow
 * write-ups, move them to content/templates/ and mirror the formula loader.
 */
export const TEMPLATES: Template[] = [
  {
    slug: 'profit-and-loss-statement',
    title: 'Profit and loss statement',
    summary: 'Twelve-month P&L with margins, a month-in-focus summary and quarterly totals',
    description:
      'A free monthly profit and loss statement template for Excel, with gross profit, EBITDA, net profit and margins calculated for every month. Type each month\'s revenue, cost of sales, operating expenses, depreciation, interest and tax in the blue cells, and every total, margin and % of revenue follows, with losses shown in red. A summary sheet shows any month you pick beside the year to date and the full year, with a quarterly view and checks that confirm the totals agree.',
    category: 'Accounting',
    difficulty: 'Beginner',
    sheets: 4,
    formulas: ['INDEX', 'MATCH', 'SUM', 'IFERROR'],
    file: '/downloads/profit-and-loss-statement.xlsx',
  },
  {
    slug: 'annual-business-budget',
    title: 'Annual business budget',
    summary: 'Build next year\'s budget from sales, headcount and costs, by month and department',
    description:
      'A free annual business budget template for Excel that builds twelve months of revenue, payroll and costs into a budgeted profit and loss. Enter units and prices for each revenue line, roles with salaries and start dates, and every other cost with its department. Revenue follows a seasonal pattern you set, payroll starts in the month a hire joins, and each expense is budgeted monthly, annually, as a % of revenue or as a one-off. A summary gives the year by quarter and the cost and headcount of each department, ready to track against actuals in the budget vs actual template.',
    category: 'Finance',
    difficulty: 'Intermediate',
    sheets: 7,
    formulas: ['SUMIFS', 'SUMPRODUCT', 'ROUND', 'IF'],
    file: '/downloads/annual-business-budget.xlsx',
  },
  {
    slug: 'purchase-order',
    title: 'Purchase order',
    summary: 'Printable purchase order with sales tax, plus a log that tracks late deliveries',
    description:
      'Your details and tax rate go in once, then each order needs only a PO number, a vendor and its line items — quantity times unit price, sales tax and the total all calculate, and the page prints to one sheet. The log is the half that matters: add a row as you send each order, enter what arrives against it, and Days late and Delivery status maintain themselves. It is the payables mirror of the invoice register, aging what you have committed to spend rather than what you are owed.',
    category: 'Accounting',
    difficulty: 'Intermediate',
    sheets: 5,
    formulas: ['SUMIFS', 'COUNTIFS', 'IF', 'ROUND'],
    file: '/downloads/purchase-order.xlsx',
  },
  {
    slug: 'debt-payoff-calculator',
    title: 'Debt payoff calculator',
    summary: 'Snowball against avalanche, with the debt-free date and interest each one costs',
    description:
      'Enter up to five debts with balance, rate and minimum payment, then the extra you can afford each month. Two full schedules build themselves — snowball paying the smallest balance first, avalanche the highest rate first — and the comparison shows months to clear, the debt-free date and the interest each method costs. When a debt clears, its minimum rolls into the next one, and any money left over in the month it clears goes straight to the next debt in line.',
    category: 'Personal finance',
    difficulty: 'Intermediate',
    sheets: 5,
    formulas: ['SUMPRODUCT', 'COUNTIF', 'EDATE', 'ROUND'],
    file: '/downloads/debt-payoff-calculator.xlsx',
  },
  {
    slug: 'personal-budget-planner',
    title: 'Personal budget planner',
    summary: 'A full year of household income and spending, with a running balance',
    description:
      'Twelve months across, income and seventeen spending lines down, grouped into housing, food, transport, debt, savings and discretionary. Each month shows its own surplus or deficit, and a running balance carries it forward so a good January is visibly still covering you in June. The summary re-reads for any month you pick, using INDEX and MATCH rather than XLOOKUP so it opens in every version of Excel.',
    category: 'Personal finance',
    difficulty: 'Beginner',
    sheets: 3,
    formulas: ['INDEX', 'MATCH', 'SUMIF', 'SUMPRODUCT'],
    file: '/downloads/personal-budget-planner.xlsx',
  },
  {
    slug: 'monthly-budget-planner',
    title: 'Monthly budget tracker',
    summary: 'One month of spending against plan, from a simple transaction log',
    description:
      'Enter what you plan to spend by category, then log transactions as they happen. Budgeted, actual, variance and percentage used fill in on their own, and a category turns amber at ninety percent and red once you pass it. Category names come from a dropdown, so a typo cannot quietly split one category into two.',
    category: 'Personal finance',
    difficulty: 'Beginner',
    sheets: 4,
    formulas: ['SUMIFS', 'IFERROR', 'SUM'],
    file: '/downloads/monthly-budget-planner.xlsx',
  },
  {
    slug: 'invoice-template',
    title: 'Invoice template',
    summary: 'Printable invoice with sales tax and due dates, plus a log of what you are owed',
    description:
      'Your business details go in once on the Settings sheet and flow onto every invoice. Line items total themselves, sales tax calculates from a rate you control, and the due date follows your payment terms. A separate log tracks what has been sent and shows what you are still owed.',
    category: 'Accounting',
    difficulty: 'Beginner',
    sheets: 4,
    formulas: ['SUMIFS', 'ROUND', 'IF'],
    file: '/downloads/invoice-template.xlsx',
  },
  {
    slug: 'project-tracker-gantt',
    title: 'Project tracker with Gantt',
    summary: 'Tasks and dates on a Gantt chart that redraws itself when a date changes',
    description:
      'Tasks, owners, dates and progress on the left; a six-week timeline on the right. There are no shapes and nothing is drawn by hand — each timeline cell fills itself when its date falls inside a task, so changing a date redraws the chart instantly. Weekends shade automatically and completed tasks turn green.',
    category: 'Operations',
    difficulty: 'Intermediate',
    sheets: 3,
    formulas: ['NETWORKDAYS', 'COUNTIF', 'WEEKDAY'],
    file: '/downloads/project-tracker-gantt.xlsx',
  },
  {
    slug: 'attendance-tracker',
    title: 'Attendance and leave tracker',
    summary: 'A month of staff attendance codes that total per person and per team',
    description:
      'One row per person, one column per day, and seven attendance codes entered from a dropdown so nothing is ever mistyped. Each code totals per person on the right and across the team on the summary sheet. Change the month in one cell and every column heading follows.',
    category: 'HR',
    difficulty: 'Beginner',
    sheets: 4,
    formulas: ['COUNTIF', 'WEEKDAY', 'SUM'],
    file: '/downloads/attendance-tracker.xlsx',
  },
  {
    slug: 'cash-flow-forecast',
    title: 'Cash flow forecast',
    summary: '13-week rolling cash forecast with a buffer alert and actual against forecast',
    description:
      'A rolling thirteen-week cash forecast with opening balance, receipts, payments and a running closing position, flagged whenever it drops below the cash buffer you set. An Actuals sheet takes the real closing balance for each week and shows the variance against the forecast, so you can see where it drifted and why.',
    category: 'Finance',
    difficulty: 'Intermediate',
    sheets: 4,
    formulas: ['SUM', 'IF', 'ABS'],
    file: '/downloads/cash-flow-forecast.xlsx',
  },
  {
    slug: 'budget-vs-actual',
    title: 'Budget vs actual',
    summary: 'Budget against actual by department and month, with variance flags',
    description:
      'Compare budget against actual by department and month, with absolute and percentage variance. A dashboard shows year to date by department and the full year by category, and flags anything over or under by more than a tolerance you set.',
    category: 'Finance',
    difficulty: 'Intermediate',
    sheets: 5,
    formulas: ['SUMIFS', 'SUMPRODUCT', 'IF'],
    file: '/downloads/budget-vs-actual.xlsx',
  },
  {
    slug: 'bank-reconciliation',
    title: 'Bank reconciliation',
    summary: 'Match the bank statement to your ledger and build the reconciliation',
    description:
      'Paste the bank statement on one sheet and the ledger on another. Each line is matched one to one on amount, so two payments of the same amount cannot both clear against one statement line. Unmatched lines are flagged, and the reconciliation statement works from the opening balance to deposits in transit and outstanding checks.',
    category: 'Accounting',
    difficulty: 'Advanced',
    sheets: 4,
    formulas: ['COUNTIF', 'SUMIFS', 'AGGREGATE', 'INDEX'],
    file: '/downloads/bank-reconciliation.xlsx',
  },
  {
    slug: 'inventory-tracker',
    title: 'Inventory tracker',
    summary: 'Stock in and out by SKU, with reorder alerts and inventory value',
    description:
      'Track opening quantity, receipts, issues and reorder point by SKU. Closing quantity and value calculate on each row, items at or below their reorder point are flagged, and the summary totals inventory value on a periodic basis.',
    category: 'Operations',
    difficulty: 'Beginner',
    sheets: 3,
    formulas: ['SUMIFS', 'COUNTIFS', 'IF'],
    file: '/downloads/inventory-tracker.xlsx',
  },
  {
    slug: 'invoice-register',
    title: 'Invoice register',
    summary: 'Receivables aged into 30, 60 and 90-day buckets, with follow-up dates',
    description:
      'A receivables register with automatic aging into current, 30, 60 and 90-plus day buckets, plus a follow-up date column that flags what needs chasing this week.',
    category: 'Accounting',
    difficulty: 'Beginner',
    sheets: 3,
    formulas: ['SUMIFS', 'COUNTIFS', 'TODAY'],
    file: '/downloads/invoice-register.xlsx',
  },
  {
    slug: 'kpi-dashboard',
    title: 'KPI dashboard',
    summary: 'A one-page KPI dashboard driven by a single data sheet',
    description:
      'A one-page dashboard where every figure reads from one clean data sheet: headline totals, revenue by region and channel, and a month-by-month table for the year you pick. Change the data and the whole dashboard updates. Built to be handed to someone else without breaking, and ready for charts on top of the summary tables.',
    category: 'Reporting',
    difficulty: 'Advanced',
    sheets: 3,
    formulas: ['SUMIFS', 'COUNTIFS', 'DATE'],
    file: '/downloads/kpi-dashboard.xlsx',
  },
  {
    slug: 'timesheet',
    title: 'Timesheet and overtime',
    summary: 'Weekly hours with overtime rules, night shifts and cost by project',
    description:
      'Weekly timesheet that handles night shifts past midnight, applies overtime either weekly over 40 hours or daily over a set number of hours, splits hours by project code and costs standard and overtime hours at your hourly rate.',
    category: 'HR',
    difficulty: 'Intermediate',
    sheets: 3,
    formulas: ['SUMIFS', 'MOD', 'IF'],
    file: '/downloads/timesheet.xlsx',
  },
  {
    slug: 'loan-amortization',
    title: 'Loan amortization',
    summary: 'Full loan repayment schedule, with the effect of extra payments',
    description:
      'Generate a complete repayment schedule from principal, rate and term. Add a fixed extra payment each month and see the effect on interest paid and the payoff date.',
    category: 'Finance',
    difficulty: 'Intermediate',
    sheets: 2,
    formulas: ['PMT', 'EDATE', 'ROUND'],
    file: '/downloads/loan-amortization.xlsx',
  },
  {
    slug: 'accounts-payable-register',
    title: 'Accounts payable register',
    summary: 'Bills aged by due date, with a duplicate invoice check and vendor statement match',
    description:
      'Enter each bill with its payment terms and the due date, days overdue and aging bucket calculate. Every bill is compared with every other one, so the same invoice entered twice is flagged even when the number was typed two different ways. An aging grid totals by vendor, and a statement check matches a vendor statement to your register line by line and explains the difference.',
    category: 'Accounting',
    difficulty: 'Intermediate',
    sheets: 5,
    formulas: ['VLOOKUP', 'SUMIFS', 'COUNTIFS', 'SUBSTITUTE', 'TRIM'],
    file: '/downloads/accounts-payable-register.xlsx',
  },
  {
    slug: 'prepaid-expense-schedule',
    title: 'Prepaid expense schedule',
    summary: 'Monthly amortization of insurance, software and other prepayments',
    description:
      'List each prepayment with its amount, service start and number of months. The monthly charge, the expense in each of twelve months and the closing balance all calculate, with rounding absorbed in the final month so every item clears to zero. A summary gives the expense to post and the prepaid balance to agree to your ledger at each month end.',
    category: 'Accounting',
    difficulty: 'Intermediate',
    sheets: 4,
    formulas: ['EOMONTH', 'ROUND', 'SUMIFS', 'IF'],
    file: '/downloads/prepaid-expense-schedule.xlsx',
  },
  {
    slug: 'accrued-expenses-schedule',
    title: 'Accrued expenses schedule',
    summary: 'Month-end accruals, the journal entry and its reversal',
    description:
      'Record each cost incurred but not yet billed at month end, with the account and the basis for the amount. The workbook builds the accrual journal by account, the reversal for the first day of the next month, and compares each accrual with the invoice that follows so you can see how good your estimates are.',
    category: 'Accounting',
    difficulty: 'Intermediate',
    sheets: 5,
    formulas: ['SUMIFS', 'COUNTIFS', 'EOMONTH', 'IF'],
    file: '/downloads/accrued-expenses-schedule.xlsx',
  },
  {
    slug: 'audit-sample-selector',
    title: 'Audit sample selector',
    summary: 'Key items plus a random audit sample that a reviewer can reproduce',
    description:
      'Paste a population of up to 2,000 transactions. Every item above your threshold is selected as a key item, and a random sample of the size you choose is drawn from the rest. The selection uses a seed instead of RAND, so it does not move while you test and a reviewer can reproduce it. Coverage and exceptions are summarized for the working papers.',
    category: 'Accounting',
    difficulty: 'Advanced',
    sheets: 6,
    formulas: ['COUNTIF', 'INDEX', 'MATCH', 'IF'],
    file: '/downloads/audit-sample-selector.xlsx',
  },
];

export function getTemplate(slug: string): Template | undefined {
  return TEMPLATES.find((t) => t.slug === slug);
}

export function getTemplateCategories(): string[] {
  return ['All', ...Array.from(new Set(TEMPLATES.map((t) => t.category))).sort()];
}
