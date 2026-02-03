/**
 * Financial Dashboard - FIXED VERSION
 * Fast processing with batched calls
 */

const SPREADSHEET_ID = '1BuUd03l1hkjx_l7AutufV_FAhuby665HI16886tV7lA';
const SHEET_NAME = 'Data';
const LOGO_FILE_ID = '1EggdNePs1WHWw0TbgmGhVksXZOigP4r1';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Dashboard')
    .setTitle('Financial Dashboard')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function testConnection() {
  Logger.log('Testing...');
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    Logger.log(sheet ? '✓ Sheet found' : '✗ Sheet not found');
  } catch (error) {
    Logger.log('✗ ERROR: ' + error);
  }
}

function getAllData() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    
    if (!sheet) {
      return { success: false, error: 'Sheet not found' };
    }
    
    const values = sheet.getDataRange().getValues();
    
    if (values.length < 2) {
      return { success: false, error: 'No data' };
    }
    
    const data = [];
    
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      if (!row[0]) continue;
      
      let monthStr = '';
      if (row[1]) {
        const date = new Date(row[1]);
        const monthNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
        monthStr = monthNames[date.getMonth()] + '-' + String(date.getFullYear()).slice(-2);
      }
      
      data.push({
        accountName: String(row[0] || ''),
        month: monthStr,
        branchCode: String(row[2] || ''),
        actualAmount: parseFloat(row[3]) || 0,
        budgetedAmount: parseFloat(row[4]) || 0,
        accountCategory: String(row[5] || ''),
        accountClass: String(row[6] || '')
      });
    }
    
    return {
      success: true,
      data: data,
      recordCount: data.length
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getFilteredData(filters) {
  try {
    const allDataResult = getAllData();
    
    if (!allDataResult.success) {
      return allDataResult;
    }
    
    let data = allDataResult.data;
    
    // Branch filter - support multiple branches
    if (filters.branchCode && filters.branchCode.length > 0 && !filters.branchCode.includes('all')) {
      data = data.filter(row => filters.branchCode.includes(row.branchCode));
    }
    
    // Month filter
    if (filters.month && filters.month !== 'all') {
      data = data.filter(row => row.month === filters.month);
    }
    
    // Date range
    if (filters.fromMonth && filters.toMonth) {
      data = data.filter(row => row.month >= filters.fromMonth && row.month <= filters.toMonth);
    }
    
    return {
      success: true,
      data: data,
      recordCount: data.length
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getFilterOptions() {
  try {
    const allDataResult = getAllData();
    
    if (!allDataResult.success) {
      return allDataResult;
    }
    
    const data = allDataResult.data;
    const months = [...new Set(data.map(row => row.month))].filter(x => x).sort();
    const branchCodes = [...new Set(data.map(row => row.branchCode))].filter(x => x).sort();
    
    return {
      success: true,
      months: months,
      branchCodes: branchCodes
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * BATCHED PROCESSING - All calculations in ONE call
 * This is the FIX for slow updates!
 */
function processAllData(data) {
  try {
    const result = {
      success: true,
      metrics: {},
      branches: [],
      trends: [],
      exceptions: {}
    };
    
    // Calculate metrics
    const metricsResult = calculateMetrics(data);
    if (metricsResult.success) {
      result.metrics = metricsResult.metrics;
    }
    
    // Calculate branches
    const branchResult = getBranchPerformance(data);
    if (branchResult.success) {
      result.branches = branchResult.branches;
    }
    
    // Calculate trends
    const trendResult = getTrendData(data);
    if (trendResult.success) {
      result.trends = trendResult.trends;
    }
    
    // Calculate exceptions
    const exceptionResult = getExceptions(data);
    if (exceptionResult.success) {
      result.exceptions = exceptionResult.exceptions;
    }
    
    return result;
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function calculateMetrics(data) {
  try {
    const metrics = {
      revenue: 0,
      budgetedRevenue: 0,
      costOfSales: 0,
      budgetedCostOfSales: 0,
      administrativeExpenses: 0,
      budgetedAdministrativeExpenses: 0,
      employeeBenefitExpenses: 0,
      budgetedEmployeeBenefitExpenses: 0,
      operatingExpenses: 0,
      budgetedOperatingExpenses: 0,
      sellingExpenses: 0,
      budgetedSellingExpenses: 0,
      interestCost: 0,
      budgetedInterestCost: 0,
      otherIncome: 0,
      budgetedOtherIncome: 0
    };
    
    data.forEach(row => {
      const actual = row.actualAmount || 0;
      const budget = row.budgetedAmount || 0;
      const category = (row.accountCategory || '').toLowerCase();
      
      if (category === 'revenue') {
        metrics.revenue += actual;
        metrics.budgetedRevenue += budget;
      } else if (category === 'cost of sales') {
        metrics.costOfSales += actual;
        metrics.budgetedCostOfSales += budget;
      } else if (category === 'administrative expenses') {
        metrics.administrativeExpenses += actual;
        metrics.budgetedAdministrativeExpenses += budget;
      } else if (category === 'employee benefit expenses') {
        metrics.employeeBenefitExpenses += actual;
        metrics.budgetedEmployeeBenefitExpenses += budget;
      } else if (category === 'operating expenses') {
        metrics.operatingExpenses += actual;
        metrics.budgetedOperatingExpenses += budget;
      } else if (category === 'selling and distribution expenses') {
        metrics.sellingExpenses += actual;
        metrics.budgetedSellingExpenses += budget;
      } else if (category === 'interest cost') {
        metrics.interestCost += actual;
        metrics.budgetedInterestCost += budget;
      } else if (category === 'other income') {
        metrics.otherIncome += actual;
        metrics.budgetedOtherIncome += budget;
      }
    });
    
    // CARD CALCULATIONS:
    // Total Revenue = Revenue + Other Income - Cost of Sales
    metrics.totalRevenue = metrics.revenue + metrics.otherIncome - metrics.costOfSales;
    metrics.budgetedTotalRevenue = metrics.budgetedRevenue + metrics.budgetedOtherIncome - metrics.budgetedCostOfSales;
    
    // Total Expenses = Sum of all expense categories
    metrics.totalExpenses = metrics.administrativeExpenses + 
                           metrics.employeeBenefitExpenses + 
                           metrics.operatingExpenses + 
                           metrics.sellingExpenses;
    metrics.budgetedTotalExpenses = metrics.budgetedAdministrativeExpenses + 
                                   metrics.budgetedEmployeeBenefitExpenses + 
                                   metrics.budgetedOperatingExpenses + 
                                   metrics.budgetedSellingExpenses;
    
    // Gross Profit = Revenue - Cost of Sales - Total Expenses
    metrics.grossProfit = metrics.revenue - metrics.costOfSales - metrics.totalExpenses;
    metrics.budgetedGrossProfit = metrics.budgetedRevenue - metrics.budgetedCostOfSales - metrics.budgetedTotalExpenses;
    
    // EBITDA = Gross Profit - Interest Cost
    metrics.ebitda = metrics.grossProfit - metrics.interestCost;
    metrics.budgetedEbitda = metrics.budgetedGrossProfit - metrics.budgetedInterestCost;
    
    // Net Profit = EBITDA (Interest already subtracted)
    metrics.netProfit = metrics.ebitda;
    metrics.budgetedNetProfit = metrics.budgetedEbitda;
    
    // Variances
    metrics.revenueVariance = metrics.totalRevenue - metrics.budgetedTotalRevenue;
    metrics.revenueVariancePct = metrics.budgetedTotalRevenue !== 0 
      ? ((metrics.revenueVariance / metrics.budgetedTotalRevenue) * 100) : 0;
    
    metrics.grossProfitVariance = metrics.grossProfit - metrics.budgetedGrossProfit;
    metrics.grossProfitVariancePct = metrics.budgetedGrossProfit !== 0 
      ? ((metrics.grossProfitVariance / metrics.budgetedGrossProfit) * 100) : 0;
    
    metrics.expensesVariance = metrics.totalExpenses - metrics.budgetedTotalExpenses;
    metrics.expensesVariancePct = metrics.budgetedTotalExpenses !== 0 
      ? ((metrics.expensesVariance / metrics.budgetedTotalExpenses) * 100) : 0;
    
    metrics.ebitdaVariance = metrics.ebitda - metrics.budgetedEbitda;
    metrics.ebitdaVariancePct = metrics.budgetedEbitda !== 0 
      ? ((metrics.ebitdaVariance / metrics.budgetedEbitda) * 100) : 0;
    
    metrics.netProfitVariance = metrics.netProfit - metrics.budgetedNetProfit;
    metrics.netProfitVariancePct = metrics.budgetedNetProfit !== 0 
      ? ((metrics.netProfitVariance / metrics.budgetedNetProfit) * 100) : 0;
    
    // Margins
    metrics.grossMargin = metrics.totalRevenue !== 0 
      ? ((metrics.grossProfit / metrics.totalRevenue) * 100) : 0;
    
    metrics.ebitdaMargin = metrics.totalRevenue !== 0 
      ? ((metrics.ebitda / metrics.totalRevenue) * 100) : 0;
    
    metrics.netProfitMargin = metrics.totalRevenue !== 0 
      ? ((metrics.netProfit / metrics.totalRevenue) * 100) : 0;
    
    metrics.expenseRatio = metrics.totalRevenue !== 0 
      ? ((metrics.totalExpenses / metrics.totalRevenue) * 100) : 0;
    
    return { success: true, metrics: metrics };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getBranchPerformance(data) {
  try {
    const branchData = {};
    
    data.forEach(row => {
      const branch = row.branchCode;
      if (!branch) return;
      
      if (!branchData[branch]) {
        branchData[branch] = {
          branchCode: branch,
          revenue: 0,
          budgetedRevenue: 0,
          costOfSales: 0,
          expenses: 0,
          budgetedExpenses: 0,
          interestCost: 0,
          otherIncome: 0
        };
      }
      
      const category = (row.accountCategory || '').toLowerCase();
      const actual = row.actualAmount || 0;
      const budget = row.budgetedAmount || 0;
      
      if (category === 'revenue') {
        branchData[branch].revenue += actual;
        branchData[branch].budgetedRevenue += budget;
      } else if (category === 'cost of sales') {
        branchData[branch].costOfSales += actual;
      } else if (category === 'administrative expenses' || 
                 category === 'employee benefit expenses' || 
                 category === 'operating expenses' || 
                 category === 'selling and distribution expenses') {
        branchData[branch].expenses += actual;
        branchData[branch].budgetedExpenses += budget;
      } else if (category === 'interest cost') {
        branchData[branch].interestCost += actual;
      } else if (category === 'other income') {
        branchData[branch].otherIncome += actual;
      }
    });
    
    Object.keys(branchData).forEach(branch => {
      const b = branchData[branch];
      b.totalRevenue = b.revenue + b.otherIncome - b.costOfSales;
      b.grossProfit = b.revenue - b.costOfSales - b.expenses;
      b.ebitda = b.grossProfit - b.interestCost;
      b.netProfit = b.ebitda;
      
      b.revenueVariance = b.totalRevenue - b.budgetedRevenue;
      b.revenueVariancePct = b.budgetedRevenue !== 0 
        ? ((b.revenueVariance / b.budgetedRevenue) * 100) : 0;
    });
    
    return { success: true, branches: Object.values(branchData) };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getExceptions(data) {
  try {
    const exceptions = {
      overBudget: [],
      underBudget: [],
      worstBranches: [],
      bestBranches: []
    };
    
    const branchResult = getBranchPerformance(data);
    if (branchResult.success) {
      const branches = branchResult.branches;
      
      exceptions.worstBranches = branches
        .sort((a, b) => a.netProfit - b.netProfit)
        .slice(0, 5);
      
      exceptions.bestBranches = branches
        .sort((a, b) => b.netProfit - a.netProfit)
        .slice(0, 5);
    }
    
    return { success: true, exceptions: exceptions };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getTrendData(data) {
  try {
    const monthlyData = {};
    
    data.forEach(row => {
      const month = row.month;
      if (!month) return;
      
      if (!monthlyData[month]) {
        monthlyData[month] = {
          month: month,
          revenue: 0,
          expenses: 0,
          grossProfit: 0,
          ebitda: 0,
          costOfSales: 0,
          otherIncome: 0,
          interestCost: 0
        };
      }
      
      const category = (row.accountCategory || '').toLowerCase();
      const actual = row.actualAmount || 0;
      
      if (category === 'revenue') {
        monthlyData[month].revenue += actual;
      } else if (category === 'cost of sales') {
        monthlyData[month].costOfSales += actual;
      } else if (category === 'administrative expenses' || 
                 category === 'employee benefit expenses' || 
                 category === 'operating expenses' || 
                 category === 'selling and distribution expenses') {
        monthlyData[month].expenses += actual;
      } else if (category === 'interest cost') {
        monthlyData[month].interestCost += actual;
      } else if (category === 'other income') {
        monthlyData[month].otherIncome += actual;
      }
    });
    
    Object.keys(monthlyData).forEach(month => {
      const m = monthlyData[month];
      m.totalRevenue = m.revenue + m.otherIncome - m.costOfSales;
      m.grossProfit = m.revenue - m.costOfSales - m.expenses;
      m.ebitda = m.grossProfit - m.interestCost;
    });
    
    const sortedData = Object.values(monthlyData).sort((a, b) => a.month > b.month ? 1 : -1);
    
    return { success: true, trends: sortedData };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getLogoBase64() {
  try {
    const file = DriveApp.getFileById(LOGO_FILE_ID);
    const blob = file.getBlob();
    const base64 = Utilities.base64Encode(blob.getBytes());
    const mimeType = blob.getContentType();
    
    return {
      success: true,
      base64: 'data:' + mimeType + ';base64,' + base64
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}
