import { useState, useMemo, useEffect } from "react";
import * as XLSX from "xlsx";
import Papa from "papaparse";
import {
  format,
  parseISO,
  isWithinInterval,
  startOfWeek,
  endOfWeek,
  startOfMonth,
  endOfMonth,
} from "date-fns";
import {
  LineChart, Line, XAxis, YAxis, Tooltip, CartesianGrid,
  BarChart, Bar, PieChart, Pie, Cell, Legend, ResponsiveContainer
} from "recharts";

// Helper: format currency
const currencyFormatter = (value) =>
  new Intl.NumberFormat("en-IN", { style: "currency", currency: "INR" }).format(value);

function safeParseDate(value) {
  if (!value) return null;
  if (value instanceof Date && !isNaN(value)) return value;
  
  const dateStr = String(value).trim();
  
  // Handle Date("ISO_STRING") format from MongoDB/database exports
  const dateObjMatch = dateStr.match(/^Date\("([^"]+)"\)$/);
  if (dateObjMatch) {
    const parsed = new Date(dateObjMatch[1]);
    if (!isNaN(parsed)) return parsed;
  }
  
  // Try standard Date parsing
  const iso = new Date(value);
  if (!isNaN(iso)) return iso;
  
  // Try parsing common date formats like DD/MM/YYYY or DD-MM-YYYY
  const patterns = [
    /^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/, // DD/MM/YYYY or DD-MM-YYYY
    /^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/  // YYYY/MM/DD or YYYY-MM-DD
  ];
  
  for (const pattern of patterns) {
    const match = dateStr.match(pattern);
    if (match) {
      const [, p1, p2, p3] = match;
      // Try both DD/MM/YYYY and MM/DD/YYYY interpretations
      const attempts = [
        new Date(p3, p2 - 1, p1), // DD/MM/YYYY
        new Date(p3, p1 - 1, p2), // MM/DD/YYYY
        new Date(p1, p2 - 1, p3)  // YYYY/MM/DD
      ];
      for (const attempt of attempts) {
        if (!isNaN(attempt)) return attempt;
      }
    }
  }
  
  return null;
}

function detectColumns(row) {
  const keys = Object.keys(row || {});
  const cleaned = keys.map(k => ({
    orig: k,
    key: ('' + k).replace(/^\uFEFF/, '').toLowerCase()
  }));

  const find = (pred, fallback) => (cleaned.find(c => pred(c.key)) || { orig: fallback }).orig;

  return {
    dateKey: find(k => /date|time|timestamp/.test(k), keys[0] || "timestamp"),
    amountKey: find(k => /amount|paid|total/.test(k), keys[1] || "amount_paid"),
    orderId: find(k => /order/.test(k), keys[2] || "order_id"),
    paymentId: find(k => /payment[_ ]?id|paymentid/.test(k), keys[3] || "payment_id"),
    paymentMethod: find(k => /method|payment[_ ]?method/.test(k), keys[4] || "payment_method"),
    quantity: find(k => /qty|quantity|count/.test(k), keys[5] || "quantity"),
    status: find(k => /status/.test(k), keys[6] || "status"),
    voucherCode: find(k => /voucher|promo|coupon/.test(k), keys[7] || "voucher_code"),
    currency: find(k => /currency|cur/.test(k), keys[8] || "currency")
  };
}

function normalizeRows(rows) {
  const firstValidRow = rows.find(r => Object.keys(r).length > 0);
  if (!firstValidRow) {
    console.error('No valid rows found in uploaded file');
    return { data: [], errors: ['File appears to be empty or has no valid data'] };
  }
  const columns = detectColumns(firstValidRow);
  
  console.log('Detected columns:', columns);
  console.log('First row sample:', firstValidRow);

  // helper to clean numeric strings (remove currency symbols, commas)
  const cleanNumber = (v) => {
    if (v === undefined || v === null) return NaN;
    const s = String(v).replace(/[^0-9.-]/g, "").trim();
    return s === "" ? NaN : parseFloat(s);
  };

  // Heuristic: detect if amounts are in paise (integers ~100x larger)
  const sampleAmounts = rows
    .slice(0, 30)
    .map(r => cleanNumber(r[columns.amountKey]))
    .filter(n => !isNaN(n));
  const maxSample = sampleAmounts.length ? Math.max(...sampleAmounts) : 0;
  const assumePaise = maxSample > 100000 || (maxSample > 1000 && sampleAmounts.filter(n => n % 1 === 0).length === sampleAmounts.length);
  
  console.log(`Paise detection: ${assumePaise}, max sample: ${maxSample}`);

  let failedRows = 0;
  let dateErrors = 0;
  let amountErrors = 0;
  
  const processed = rows
    .map((row, index) => {
      const rawDate = row[columns.dateKey];
      const date = safeParseDate(rawDate);

      let rawAmount = row[columns.amountKey];
      let parsed = cleanNumber(rawAmount);
      
      if (!date) {
        dateErrors++;
        if (failedRows < 3) console.warn(`Row ${index + 1}: Invalid date "${rawDate}"`);
      }
      
      if (isNaN(parsed)) {
        amountErrors++;
        if (failedRows < 3) console.warn(`Row ${index + 1}: Invalid amount "${rawAmount}"`);
        return null;
      }

      const amount = assumePaise ? parsed / 100 : parsed;

      const orderId = row[columns.orderId] || "";
      const paymentId = row[columns.paymentId] || "";
      const paymentMethod = (row[columns.paymentMethod] || "").toString();
      const quantity = parseInt(row[columns.quantity] || 1) || 1;
      const status = row[columns.status] || "";
      const voucherCodeRaw = row[columns.voucherCode];
      const voucherCode = voucherCodeRaw === "Null()" ? "-" : (voucherCodeRaw || "-");
      const currency = row[columns.currency] || null;

      if (!date || isNaN(amount)) {
        failedRows++;
        return null;
      }

      return {
        date: date.toISOString(),
        amount,
        orderId,
        paymentId,
        paymentMethod,
        quantity,
        status,
        voucherCode,
        currency
      };
    })
    .filter(Boolean);
  
  const errors = [];
  if (dateErrors > 0) errors.push(`${dateErrors} rows have invalid dates`);
  if (amountErrors > 0) errors.push(`${amountErrors} rows have invalid amounts`);
  if (failedRows > 3) console.warn(`... and ${failedRows - 3} more rows failed validation`);
  
  console.log(`Successfully processed ${processed.length}/${rows.length} rows`);
  if (errors.length > 0) console.warn('Errors found:', errors);
  
  return { data: processed, errors };
}

export default function App() {
  const [expenses, setExpenses] = useState([]);
  const [dark, setDark] = useState(() => {
    try {
      return localStorage.getItem('photobooth-dark') === '1';
    } catch (e) {
      return false;
    }
  });
  const [filter, setFilter] = useState("All");
  const [customRange, setCustomRange] = useState({ from: "", to: "" });
  const [fileName, setFileName] = useState("");
  const [selectedDate, setSelectedDate] = useState(null);
  const [paymentView, setPaymentView] = useState('transactions');
  const [parseErrors, setParseErrors] = useState([]);

  // apply dark class on mount / when `dark` changes
  useEffect(() => {
    try {
      if (dark) document.documentElement.classList.add('dark');
      else document.documentElement.classList.remove('dark');
      localStorage.setItem('photobooth-dark', dark ? '1' : '0');
    } catch (e) {}
  }, [dark]);

  const handleFile = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    setFileName(file.name);
    setParseErrors([]);

    const reader = new FileReader();
    const ext = file.name.split(".").pop().toLowerCase();

    reader.onload = (evt) => {
      let data;
      try {
        if (ext === "csv") {
          const parsed = Papa.parse(evt.target.result, { header: true, skipEmptyLines: true });
          data = parsed.data;
        } else if (ext === "xlsx") {
          const workbook = XLSX.read(new Uint8Array(evt.target.result), { type: "array" });
          const sheet = workbook.Sheets[workbook.SheetNames[0]];
          data = XLSX.utils.sheet_to_json(sheet);
        } else {
          alert("Unsupported file type. Please upload .csv or .xlsx files.");
          return;
        }
        
        console.log(`Loaded ${data.length} rows from ${file.name}`);
        const result = normalizeRows(data);
        
        if (result.data.length === 0) {
          alert(`Failed to process any rows from "${file.name}".\n\nPossible issues:\n- Date format not recognized\n- Amount column has invalid values\n\nCheck browser console (F12) for details.`);
          setParseErrors(result.errors);
        } else if (result.errors.length > 0) {
          setParseErrors(result.errors);
        }
        
        setExpenses(result.data);
      } catch (error) {
        console.error('Error reading file:', error);
        alert(`Error reading file: ${error.message}`);
      }
    };

    if (ext === "csv") reader.readAsText(file);
    else reader.readAsArrayBuffer(file);
  };

  const filteredExpenses = useMemo(() => {
    if (!expenses.length) return [];

    if (filter === "All") return expenses;

    const now = new Date();
    let start, end;

    switch (filter) {
      case "Day":
        // Set start to beginning of current day and end to end of current day
        start = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0);
        end = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59);
        break;
      case "Week":
        // Use startOfWeek and endOfWeek from date-fns, considering Sunday as start of week
        start = startOfWeek(now, { weekStartsOn: 0 });
        end = endOfWeek(now, { weekStartsOn: 0 });
        break;
      case "Month":
        start = startOfMonth(now);
        end = endOfMonth(now);
        break;
      case "Custom":
        if (!customRange.from || !customRange.to) return expenses;
        // Set time to beginning and end of day for custom range
        start = new Date(customRange.from);
        start.setHours(0, 0, 0, 0);
        end = new Date(customRange.to);
        end.setHours(23, 59, 59, 999);
        break;
      default:
        return expenses;
    }

    return expenses.filter(expense => {
      const expenseDate = parseISO(expense.date);
      return isWithinInterval(expenseDate, { start, end });
    });
  }, [expenses, filter, customRange]);

  const lineData = useMemo(() => {
    const map = {};
    filteredExpenses.forEach(e => {
      const d = format(parseISO(e.date), "yyyy-MM-dd");
      map[d] = (map[d] || 0) + e.amount;
    });
    return Object.entries(map).map(([date, amount]) => ({ date, amount }))
      .sort((a, b) => a.date.localeCompare(b.date));
  }, [filteredExpenses]);

  const quantityData = useMemo(() => {
    // Group transactions by their quantity
    const quantityGroups = {
      "Single Item (Qty: 1)": filteredExpenses.filter(e => e.quantity === 1).length,
      "Double Items (Qty: 2)": filteredExpenses.filter(e => e.quantity === 2).length,
      "Triple Items (Qty: 3)": filteredExpenses.filter(e => e.quantity === 3).length
    };

    return Object.entries(quantityGroups).map(([name, count]) => ({
      name,
      count,
      amount: filteredExpenses
        .filter(e => {
          if (name.includes("Single")) return e.quantity === 1;
          if (name.includes("Double")) return e.quantity === 2;
          if (name.includes("Triple")) return e.quantity === 3;
          return false;
        })
        .reduce((sum, e) => sum + e.amount, 0)
    }));
  }, [filteredExpenses]);

  const quantityStats = useMemo(() => {
    const quantities = filteredExpenses.map(e => e.quantity);
    return {
      total: quantities.reduce((a, b) => a + b, 0),
      average: quantities.length ? Math.round(quantities.reduce((a, b) => a + b, 0) / quantities.length * 10) / 10 : 0,
      max: Math.max(...quantities, 0),
      min: Math.min(...quantities.filter(q => q > 0), Infinity) || 0
    };
  }, [filteredExpenses]);

  const barData = useMemo(() => {
    const map = {};
    filteredExpenses.forEach(e => { map[e.category] = (map[e.category] || 0) + e.amount; });
    return Object.entries(map).map(([category, amount]) => ({ category, amount }));
  }, [filteredExpenses]);

  const COLORS = ["#4f46e5", "#10b981", "#6366f1", "#f59e0b", "#ef4444", "#8b5cf6", "#14b8a6", "#f97316"];

  // Function to get details for selected date
  const getDateDetails = (date) => {
    const dayExpenses = filteredExpenses.filter(e =>
      format(parseISO(e.date), 'yyyy-MM-dd') === date
    );
    return {
      totalAmount: dayExpenses.reduce((sum, e) => sum + e.amount, 0),
      totalQuantity: dayExpenses.reduce((sum, e) => sum + e.quantity, 0),
      voucherCount: dayExpenses.filter(e => e.voucherCode !== "-").length,
      transactions: dayExpenses.length
    };
  };

  // Function to get details for selected payment method
  const getPaymentMethodDetails = (method) => {
    const methodExpenses = filteredExpenses.filter(e =>
      e.paymentMethod.replace(/_/g, ' ') === method
    );
    return {
      totalAmount: methodExpenses.reduce((sum, e) => sum + e.amount, 0),
      totalQuantity: methodExpenses.reduce((sum, e) => sum + e.quantity, 0),
      voucherCount: methodExpenses.filter(e => e.voucherCode !== "-").length,
      transactions: methodExpenses.length
    };
  };

  const DetailsPopup = ({ title, details }) => (
    <div className="bg-white p-6 rounded-lg shadow-lg border border-gray-100 mb-4">
      <h3 className="text-lg font-semibold mb-4">{title}</h3>
      <div className="grid grid-cols-2 gap-6">
        <div>
          <p className="text-gray-500 text-sm mb-1">Total Amount</p>
          <p className="text-xl font-semibold text-gray-900">{currencyFormatter(details.totalAmount)}</p>
        </div>
        <div>
          <p className="text-gray-500 text-sm mb-1">Total Quantity</p>
          <p className="text-xl font-semibold text-gray-900">{details.totalQuantity}</p>
        </div>
        <div>
          <p className="text-gray-500 text-sm mb-1">Vouchers Used</p>
          <p className="text-xl font-semibold text-gray-900">{details.voucherCount}</p>
        </div>
        <div>
          <p className="text-gray-500 text-sm mb-1">Transactions</p>
          <p className="text-xl font-semibold text-gray-900">{details.transactions}</p>
        </div>
      </div>
    </div>
  );

  return (
    <div className="min-h-screen bg-gradient-to-br from-gray-50 to-gray-100 dark:from-gray-900 dark:to-gray-800 p-2 sm:p-4 text-gray-900 dark:text-gray-100">
      <div className="max-w-7xl mx-auto space-y-3 sm:space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
          <h1 className="text-xl sm:text-3xl font-bold text-gray-800 dark:text-gray-100">
            Sales Analytics
          </h1>
          <div className="flex items-center gap-3">
            <button
              onClick={() => setDark(d => !d)}
              className="px-3 py-2 rounded-md bg-gray-100 dark:bg-gray-800 text-xs sm:text-sm text-gray-700 dark:text-gray-200 hover:opacity-90 transition"
              aria-pressed={dark}
              title="Toggle dark mode"
            >
              {dark ? 'Dark' : 'Light'}
            </button>
          </div>
          <div className="flex items-center text-xs sm:text-sm text-gray-500">
            Last updated: {format(new Date(), 'MMM dd, yyyy HH:mm')}
          </div>
        </div>

        {/* File Upload */}
  <div className="bg-white dark:bg-gray-800 p-3 sm:p-4 rounded-xl shadow-lg border border-gray-200/50 dark:border-gray-700 hover:border-blue-200/50 transition-all duration-300">
          <label className="cursor-pointer block text-center">
            <div className="flex items-center justify-center gap-3">
              <div className="p-2 bg-blue-50 rounded-full">
                <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5 text-blue-600" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12" />
                </svg>
              </div>
              <div>
                <div className="text-sm font-medium text-gray-700 dark:text-gray-300">
                  {fileName ? `Analyzing: ${fileName}` : "Drop CSV/Excel or click to browse"}
                </div>
              </div>
            </div>
            <input type="file" accept=".csv,.xlsx" onChange={handleFile} className="hidden" />
          </label>
          
          {parseErrors.length > 0 && (
            <div className="mt-3 p-3 bg-yellow-50 dark:bg-yellow-900/20 border border-yellow-200 dark:border-yellow-800 rounded-lg">
              <div className="flex items-start gap-2">
                <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5 text-yellow-600 dark:text-yellow-500 flex-shrink-0 mt-0.5" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 9v2m0 4h.01m-6.938 4h13.856c1.54 0 2.502-1.667 1.732-3L13.732 4c-.77-1.333-2.694-1.333-3.464 0L3.34 16c-.77 1.333.192 3 1.732 3z" />
                </svg>
                <div className="flex-1">
                  <p className="text-sm font-medium text-yellow-800 dark:text-yellow-200">Warning: Some rows couldn't be processed</p>
                  <ul className="mt-1 text-xs text-yellow-700 dark:text-yellow-300 list-disc list-inside">
                    {parseErrors.map((err, i) => <li key={i}>{err}</li>)}
                  </ul>
                  <p className="mt-2 text-xs text-yellow-600 dark:text-yellow-400">
                    Press F12 to open browser console for detailed debugging info.
                  </p>
                </div>
              </div>
            </div>
          )}
        </div>

        {/* Filters */}
  <div className="bg-white dark:bg-gray-800 p-3 sm:p-4 rounded-xl shadow-lg border border-gray-200/50 dark:border-gray-700">
          <div className="flex flex-wrap justify-center sm:justify-start gap-2 sm:gap-3 mb-4">
            {["All", "Day", "Week", "Month", "Custom"].map(f => (
              <button
                key={f}
                onClick={() => {
                  setFilter(f);
                  if (f !== "Custom") {
                    setCustomRange({ from: "", to: "" });
                  }
                }}
                className={`px-3 sm:px-4 py-1.5 sm:py-2 rounded-full text-xs sm:text-sm font-medium transition-all duration-300
                ${filter === f
                    ? "bg-blue-600 text-white shadow-sm"
                    : "bg-gray-50 text-gray-600 hover:bg-gray-100 hover:shadow-sm border border-gray-200/50"}`}
              >
                {f}
              </button>
            ))}
          </div>

          {filter === "Custom" && (
            <div className="flex flex-wrap items-center gap-4">
              <div className="flex items-center gap-2">
                <label className="text-sm font-medium text-gray-700">From:</label>
                <input
                  type="date"
                  value={customRange.from}
                  onChange={e => setCustomRange({ ...customRange, from: e.target.value })}
                  className="border-2 px-3 py-2 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-all duration-300 hover:border-blue-200"
                />
              </div>
              <div className="flex items-center gap-2">
                <label className="text-sm font-medium text-gray-700">To:</label>
                <input
                  type="date"
                  value={customRange.to}
                  onChange={e => setCustomRange({ ...customRange, to: e.target.value })}
                  className="border-2 px-3 py-2 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-all duration-300 hover:border-blue-200"
                />
              </div>
              {(customRange.from || customRange.to) && (
                <button
                  onClick={() => setCustomRange({ from: "", to: "" })}
                  className="text-sm text-gray-500 hover:text-gray-700"
                >
                  Clear Dates
                </button>
              )}
            </div>
          )}
          <div className="mt-2 text-sm text-gray-500">
            {filter !== "All" && (
              <span>
                Showing data for: {" "}
                {filter === "Custom"
                  ? (customRange.from && customRange.to
                    ? `${format(new Date(customRange.from), 'MMM dd, yyyy')} to ${format(new Date(customRange.to), 'MMM dd, yyyy')}`
                    : "Select both dates")
                  : filter === "Day"
                    ? format(new Date(), 'MMMM dd, yyyy')
                    : filter === "Week"
                      ? `${format(startOfWeek(new Date(), { weekStartsOn: 0 }), 'MMM dd')} - ${format(endOfWeek(new Date(), { weekStartsOn: 0 }), 'MMM dd, yyyy')}`
                      : `${format(new Date(), 'MMMM yyyy')}`
                }
              </span>
            )}
          </div>
        </div>

        {/* Summary Cards */}
        <div className="grid grid-cols-1 xs:grid-cols-2 lg:grid-cols-4 gap-3">
          <div className="bg-gradient-to-br from-indigo-50 to-white dark:from-indigo-900 dark:to-gray-800 p-3 rounded-xl shadow-sm border border-indigo-100 dark:border-indigo-800">
            <div className="flex items-center gap-2 mb-2">
              <div className="p-1.5 bg-indigo-100 rounded-lg">
                <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 text-indigo-600" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 8c-1.657 0-3 .895-3 2s1.343 2 3 2 3 .895 3 2-1.343 2-3 2m0-8c1.11 0 2.08.402 2.599 1M12 8V7m0 1v8m0 0v1m0-1c-1.11 0-2.08-.402-2.599-1M21 12a9 9 0 11-18 0 9 9 0 0118 0z" />
                </svg>
              </div>
              <p className="text-xs font-medium text-indigo-600">Total Earning</p>
            </div>
            <div>
              <p className="text-lg sm:text-xl font-bold text-gray-800 mb-0.5">{currencyFormatter(filteredExpenses.reduce((a, b) => a + b.amount, 0))}</p>
              <p className="text-xs text-indigo-500">
                {filteredExpenses.length} transactions
              </p>
            </div>
          </div>

          <div className="bg-gradient-to-br from-emerald-50 to-white dark:from-emerald-900 dark:to-gray-800 p-3 sm:p-4 rounded-xl shadow-lg border border-emerald-100 dark:border-emerald-800 hover:shadow-xl transition-shadow duration-300">
            <div className="flex items-center gap-3 mb-2">
              <div className="p-1.5 bg-emerald-100 rounded-lg">
                <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 text-emerald-600" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M16 11V7a4 4 0 00-8 0v4M5 9h14l1 12H4L5 9z" />
                </svg>
              </div>
              <p className="text-xs sm:text-sm font-medium text-emerald-600">Total Items</p>
            </div>
            <div className="space-y-1">
              <p className="text-xl sm:text-2xl font-bold text-gray-800">
                {filteredExpenses.reduce((sum, exp) => sum + exp.quantity, 0)}
              </p>
              <p className="text-xs text-emerald-500 font-medium">
                All transactions
              </p>
            </div>
          </div>

          <div className="bg-gradient-to-br from-violet-50 to-white dark:from-violet-900 dark:to-gray-800 p-3 sm:p-4 rounded-xl shadow-lg border border-violet-100 dark:border-violet-800 hover:shadow-xl transition-shadow duration-300">
            <div className="flex items-center gap-3 mb-2">
              <div className="p-1.5 bg-violet-100 rounded-lg">
                <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 text-violet-600" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M3 10h18M7 15h1m4 0h1m-7 4h12a3 3 0 003-3V8a3 3 0 00-3-3H6a3 3 0 00-3 3v8a3 3 0 003 3z" />
                </svg>
              </div>
              <p className="text-xs sm:text-sm font-medium text-violet-600">Top Payment</p>
            </div>
            <div className="space-y-1">
              <p className="text-xl sm:text-2xl font-bold text-gray-800 capitalize">
                {Object.entries(
                  filteredExpenses.reduce((acc, curr) => {
                    const method = curr.paymentMethod;
                    acc[method] = (acc[method] || 0) + 1;
                    return acc;
                  }, {})
                )
                  .sort((a, b) => b[1] - a[1])[0]?.[0]
                  .split('_')[0] || "-"}
              </p>
              <p className="text-xs text-violet-500 font-medium">
                Most transactions
              </p>
            </div>
          </div>

          <div className="bg-gradient-to-br from-amber-50 to-white dark:from-amber-900 dark:to-gray-800 p-3 sm:p-4 rounded-xl shadow-lg border border-amber-100 dark:border-amber-800 hover:shadow-xl transition-shadow duration-300">
            <div className="flex items-center gap-3 mb-2">
              <div className="p-1.5 bg-amber-100 rounded-lg">
                <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 text-amber-600" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M15 5v2m0 4v2m0 4v2M5 5a2 2 0 00-2 2v3a2 2 0 110 4v3a2 2 0 002 2h14a2 2 0 002-2v-3a2 2 0 110-4V7a2 2 0 00-2-2H5z" />
                </svg>
              </div>
              <p className="text-xs sm:text-sm font-medium text-amber-600">Vouchers</p>
            </div>
            <div className="space-y-1">
              <p className="text-xl sm:text-2xl font-bold text-gray-800">
                {filteredExpenses.filter(e => e.voucherCode !== "-").length}
              </p>
              <p className="text-xs text-amber-500 font-medium">
                {Math.round(filteredExpenses.filter(e => e.voucherCode !== "-").length / filteredExpenses.length * 100)}% of transactions
              </p>
            </div>
          </div>
        </div>

        {/* Charts */}
        <div className="grid grid-cols-1 md:grid-cols-2 gap-3 mt-3 sm:gap-4 sm:mt-4">
          <div className="bg-white dark:bg-gray-800 p-2 sm:p-4 rounded-xl shadow-lg border border-gray-200/50 dark:border-gray-700 hover:border-blue-200/50 transition-all duration-300">
            <div className="flex justify-between items-center mb-3">
              <div>
                <h2 className="text-base font-semibold bg-gradient-to-r from-blue-600 to-blue-800 bg-clip-text text-transparent">Spending Trend</h2>
                <p className="text-xs text-gray-500">Daily transaction analysis</p>
              </div>
              {selectedDate && (
                <button
                  onClick={() => setSelectedDate(null)}
                  className="text-sm text-blue-600 hover:text-blue-700 font-medium"
                >
                  Clear Selection
                </button>
              )}
            </div>
            <p className="text-sm text-gray-500 mb-4">Click on any data point to see detailed information</p>
            {selectedDate && (
              <DetailsPopup
                title={`Details for ${selectedDate}`}
                details={getDateDetails(selectedDate)}
              />
            )}
            <ResponsiveContainer width="100%" height={250} className="mt-4">
              <LineChart data={lineData} margin={{ top: 5, right: 10, left: 0, bottom: 20 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#f0f0f0" />
                <XAxis
                  dataKey="date"
                  tick={{ fontSize: 10 }}
                  angle={-45}
                  textAnchor="end"
                  height={50}
                  tickFormatter={(value) => format(parseISO(value), 'MMM dd')}
                />
                <YAxis
                  tick={{ fontSize: 10 }}
                  width={50}
                  tickFormatter={(value) => `₹${Math.round(value / 1000)}k`}
                />
                <Tooltip
                  formatter={value => currencyFormatter(value)}
                  labelFormatter={(value) => format(parseISO(value), 'MMM dd, yyyy')}
                />
                <Line
                  type="monotone"
                  dataKey="amount"
                  stroke="#4f46e5"
                  strokeWidth={2}
                  dot={{ r: 2 }}
                  activeDot={{ r: 5 }}
                  onClick={(data) => setSelectedDate(data.date)}
                  style={{ cursor: 'pointer' }}
                />
              </LineChart>
            </ResponsiveContainer>
          </div>

          <div className="bg-white dark:bg-gray-800 p-3 sm:p-4 rounded-xl shadow-lg border border-gray-200/50 dark:border-gray-700">
            <div className="flex flex-col">
              <div className="flex justify-between items-center mb-4">
                <div>
                  <h2 className="text-base font-semibold text-gray-800">Payment Methods</h2>
                  <p className="text-xs text-gray-500">Distribution analysis</p>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 mb-4">
                {Object.entries(
                  filteredExpenses.reduce((acc, curr) => {
                    const method = curr.paymentMethod.replace(/_/g, ' ');
                    if (!acc[method]) {
                      acc[method] = {
                        transactions: 0,
                        amount: 0,
                        quantity: 0,
                        vouchers: 0
                      };
                    }
                    acc[method].transactions += 1;
                    acc[method].amount += curr.amount;
                    acc[method].quantity += curr.quantity;
                    if (curr.voucherCode !== "-") acc[method].vouchers += 1;
                    return acc;
                  }, {})
                ).map(([method, stats]) => (
                  <div
                    key={method}
                    className="bg-gray-50 rounded-lg p-3"
                  >
                    <div className="flex items-center justify-between mb-2">
                      <h3 className="text-sm font-medium text-gray-800">{method}</h3>
                      <span className="text-xs font-medium text-gray-500">{stats.transactions} transactions</span>
                    </div>
                    <div className="flex items-center justify-between mb-1">
                      <p className="text-sm font-medium text-gray-900">{currencyFormatter(stats.amount)}</p>
                      <p className="text-xs text-gray-500">{stats.quantity} items</p>
                    </div>
                    <div className="flex items-center justify-end">
                      <span className="text-xs font-medium text-indigo-600">
                        {stats.vouchers > 0 ? `${stats.vouchers} vouchers used` : 'No vouchers'}
                      </span>
                    </div>
                  </div>
                ))}
              </div>

              <ResponsiveContainer width="100%" height={400}>
                <PieChart>
                  <Pie
                    data={Object.entries(filteredExpenses.reduce((acc, curr) => {
                      const method = curr.paymentMethod.replace(/_/g, ' ');
                      if (!acc[method]) {
                        acc[method] = {
                          transactions: 0,
                          amount: 0,
                          quantity: 0
                        };
                      }
                      acc[method].transactions += 1;
                      acc[method].amount += curr.amount;
                      acc[method].quantity += curr.quantity;
                      return acc;
                    }, {})).map(([name, value]) => ({
                      name,
                      value: paymentView === 'amount' ? value.amount :
                        paymentView === 'quantity' ? value.quantity :
                          value.transactions
                    }))}
                    dataKey="value"
                    nameKey="name"
                    outerRadius={160}
                    innerRadius={80}
                    paddingAngle={2}
                  >
                    {barData.map((entry, index) => (
                      <Cell
                        key={index}
                        fill={COLORS[index % COLORS.length]}
                      />
                    ))}
                  </Pie>
                  <Tooltip
                    formatter={(value, name) => {
                      if (paymentView === 'amount') return [currencyFormatter(value), name];
                      if (paymentView === 'quantity') return [`${value} items`, name];
                      return [`${value} transactions`, name];
                    }}
                  />
                  <Legend />
                </PieChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>

        {/* Quantity Analysis Section */}
  <div className="bg-white dark:bg-gray-800 p-6 rounded-lg shadow-sm border border-gray-100 dark:border-gray-700 mt-6">
          <h2 className="text-lg font-semibold mb-6">Quantity Analysis</h2>

          {/* Total Quantity Stats */}
          <div className="mb-6">
            <div className="p-4 bg-blue-50 rounded-lg">
              <p className="text-sm text-blue-600 mb-1">Total Quantity</p>
              <p className="text-2xl font-bold text-blue-700">{quantityStats.total}</p>
              <p className="text-xs text-blue-500 mt-1">All items purchased</p>
            </div>
          </div>

          {/* Quantity Analysis Charts */}
          <div className="grid grid-cols-1 gap-6">
            {/* Quantity Distribution */}
            <div>
              <h3 className="text-md font-semibold mb-4">Order Quantity Distribution</h3>
              <div className="grid grid-cols-1 lg:grid-cols-3 gap-6 mb-6">
                {quantityData.map((data, index) => (
                  <div key={data.name} className={`p-6 rounded-lg ${index === 0 ? 'bg-blue-50' :
                    index === 1 ? 'bg-purple-50' :
                      'bg-green-50'
                    }`}>
                    <h4 className={`text-lg font-semibold mb-2 ${index === 0 ? 'text-blue-700' :
                      index === 1 ? 'text-purple-700' :
                        'text-green-700'
                      }`}>{data.name}</h4>
                    <div className="grid grid-cols-2 gap-4">
                      <div>
                        <p className={`text-sm ${index === 0 ? 'text-blue-600' :
                          index === 1 ? 'text-purple-600' :
                            'text-green-600'
                          }`}>Orders</p>
                        <p className="text-2xl font-bold">{data.count}</p>
                      </div>
                      <div>
                        <p className={`text-sm ${index === 0 ? 'text-blue-600' :
                          index === 1 ? 'text-purple-600' :
                            'text-green-600'
                          }`}>Total Amount</p>
                        <p className="text-lg font-semibold">{currencyFormatter(data.amount)}</p>
                      </div>
                    </div>
                  </div>
                ))}
              </div>

              <ResponsiveContainer width="100%" height={400}>
                <BarChart
                  data={quantityData}
                  margin={{ top: 20, right: 60, left: 30, bottom: 20 }}
                >
                  <CartesianGrid strokeDasharray="3 3" />
                  <XAxis
                    dataKey="name"
                    tick={{ fontSize: 12 }}
                    interval={0}
                    angle={0}
                    textAnchor="middle"
                  />
                  <YAxis yAxisId="left" orientation="left" label={{ value: 'Number of Orders', angle: -90, position: 'insideLeft' }} />
                  <YAxis yAxisId="right" orientation="right" label={{ value: 'Total Amount (₹)', angle: 90, position: 'insideRight' }} />
                  <Tooltip
                    formatter={(value, name, props) => {
                      if (props.dataKey === 'count') return [`${value} orders`, 'Orders'];
                      if (props.dataKey === 'amount') return [currencyFormatter(value), 'Amount'];
                    }}
                  />
                  <Legend wrapperStyle={{ paddingTop: 20 }} />
                  <Bar yAxisId="left" dataKey="count" name="Number of Orders" fill="#8884d8" radius={[4, 4, 0, 0]} />
                  <Bar yAxisId="right" dataKey="amount" name="Total Amount" fill="#82ca9d" radius={[4, 4, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>

        {/* Detailed Transactions Table */}
  <div className="bg-white dark:bg-gray-800 p-3 sm:p-6 rounded-xl shadow-lg border border-gray-200/50 dark:border-gray-700 hover:border-blue-200/50 transition-all duration-300 mt-6">
          <div className="flex justify-between items-center mb-4">
            <div>
              <h2 className="text-lg font-semibold text-gray-800">Transaction Details</h2>
              <p className="text-sm text-gray-500">Comprehensive transaction history</p>
            </div>
            <div className="px-3 py-1 bg-blue-50 rounded-full">
              <span className="text-xs sm:text-sm font-medium text-blue-700">
                {filteredExpenses.length} transactions
              </span>
            </div>
          </div>

          <div className="overflow-x-auto -mx-1 sm:-mx-3">
            <div className="inline-block min-w-full align-middle">
              <div className="overflow-hidden border-b border-gray-200 sm:rounded-xl shadow-md">
                <table className="min-w-full divide-y divide-gray-200 table-fixed sm:table-auto">
                  <thead className="bg-gray-50">
                    <tr className="text-left text-xs font-medium text-gray-500 uppercase tracking-wider">
                      <th className="w-20 sm:w-auto px-1 sm:px-2 py-2">Date</th>
                      <th className="w-24 sm:w-auto px-1 sm:px-2 py-2">Amount</th>
                      <th className="hidden sm:table-cell px-4 py-2">Order ID</th>
                      <th className="hidden sm:table-cell px-4 py-2">Payment ID</th>
                      <th className="w-16 sm:w-auto px-1 sm:px-2 py-2">Method</th>
                      <th className="w-12 sm:w-auto px-1 sm:px-2 py-2">Qty</th>
                      <th className="hidden sm:table-cell px-4 py-2">Status</th>
                      <th className="hidden sm:table-cell px-4 py-2">Voucher</th>
                    </tr>
                  </thead>
                  <tbody className="bg-white divide-y divide-gray-200">
                    {filteredExpenses
                      .sort((a, b) => new Date(b.date) - new Date(a.date))
                      .map((expense, index) => (
                        <tr key={expense.orderId} className={index % 2 === 0 ? 'bg-white' : 'bg-gray-50'}>
                          <td className="px-1 sm:px-2 py-2 whitespace-nowrap">
                            <div className="flex flex-col text-[10px] sm:text-xs">
                              <span className="font-medium">{format(parseISO(expense.date), 'dd MMM')}</span>
                              <span className="text-gray-500">{format(parseISO(expense.date), 'HH:mm')}</span>
                            </div>
                          </td>
                          <td className="px-1 sm:px-2 py-2 whitespace-nowrap text-[10px] sm:text-xs">
                            <span className={`font-medium ${expense.amount > 1000 ? 'text-red-600' : 'text-green-600'}`}>
                              {currencyFormatter(expense.amount)}
                            </span>
                          </td>
                          <td className="hidden sm:table-cell px-4 py-2 whitespace-nowrap text-xs text-gray-500">
                            {expense.orderId}
                          </td>
                          <td className="hidden sm:table-cell px-4 py-2 whitespace-nowrap text-xs text-gray-500">
                            {expense.paymentId}
                          </td>
                          <td className="px-1 sm:px-2 py-2 whitespace-nowrap text-[10px] sm:text-xs text-gray-900 capitalize">
                            {expense.paymentMethod.replace(/_/g, ' ').split(' ')[0]}
                          </td>
                          <td className="px-1 sm:px-2 py-2 whitespace-nowrap text-[10px] sm:text-xs text-gray-900 text-center">
                            {expense.quantity}
                          </td>
                          <td className="hidden sm:table-cell px-4 py-2 whitespace-nowrap">
                            <span className={`px-1.5 py-0.5 text-xs font-medium rounded-full 
                            ${expense.status === 'completed' ? 'bg-green-100 text-green-800' : 'bg-yellow-100 text-yellow-800'}`}>
                              {expense.status}
                            </span>
                          </td>
                          <td className="hidden sm:table-cell px-4 py-2 whitespace-nowrap text-xs text-gray-900">
                            {expense.voucherCode}
                          </td>
                        </tr>
                      ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        </div>

      </div>
    </div>
  );
}