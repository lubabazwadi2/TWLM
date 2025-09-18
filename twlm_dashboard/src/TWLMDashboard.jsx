import React, { useState, useMemo } from 'react';
import {
	LineChart,
	Line,
	XAxis,
	YAxis,
	CartesianGrid,
	Tooltip,
	Legend,
	ResponsiveContainer,
	BarChart,
	Bar,
	PieChart,
	Pie,
	Cell,
	AreaChart,
	Area,
} from 'recharts';
import {
	Upload,
	FileSpreadsheet,
	TrendingUp,
	TrendingDown,
	AlertTriangle,
	CheckCircle,
	DollarSign,
	Calendar,
	Users,
	Store,
} from 'lucide-react';
import * as XLSX from 'xlsx';

const TWLMDashboard = () => {
	const [data, setData] = useState([]);
	const [isLoading, setIsLoading] = useState(false);
	const [validationResults, setValidationResults] = useState([]);
	const [activeTab, setActiveTab] = useState('overview');

	// TWLM brand colors
	const BRAND = {
		primary: '#029094',
		accent: '#800001',
		black: '#000000',
		white: '#ffffff',
	};

	// File upload handler
	const handleFileUpload = async (event) => {
		const file = event.target.files[0];
		if (!file) return;

		setIsLoading(true);
		try {
			const arrayBuffer = await file.arrayBuffer();
			const workbook = XLSX.read(arrayBuffer, { type: 'array' });
			const sheetName = workbook.SheetNames[0];
			const worksheet = workbook.Sheets[sheetName];
			const jsonData = XLSX.utils.sheet_to_json(worksheet);

			// Process and validate data
			const processedData = processData(jsonData);
			setData(processedData);

			// Validate calculations
			const validation = validateCalculations(processedData);
			setValidationResults(validation);
		} catch (error) {
			console.error('Error processing file:', error);
		}
		setIsLoading(false);
	};

	// Data processing function
	const processData = (rawData) => {
		return rawData.map((row, index) => {
			// Parse dates
			const orderDate = row['Order Date'] ? new Date(row['Order Date']) : null;
			const contractDate = row['Contract Date']
				? new Date(row['Contract Date'])
				: null;

			return {
				id: index,
				orderId: row['Order ID'],
				orderDate,
				customerName: row['Customer Name'],
				restaurantName: row['Restaurant Name'],
				branch: row['Branch'],
				revenue: parseFloat(row['Restaurant Revenue']) || 0,
				twlmExtraFee: parseFloat(row['Twlm Extra Fee']) || 0,
				totalAfterTwlmFee: parseFloat(row['Total After Twlm Fee']) || 0,
				promoCodeBearing: parseFloat(row['Promo Code Bearing Amount']) || 0,
				promoCodeName: row['Promo Code Name'],
				contractDate,
				exemptionPeriod: row['Exemption Period'],
				exemptionStatus: row['Exemption Status'],
				twlmCommissionPercent: parseFloat(row['TWLM Commission %']) || 0,
				twlmCommissionAmount: parseFloat(row['TWLM Commission Amount']) || 0,
				gatewayCommissionPercent: parseFloat(row['Gateway Commission %']) || 0,
				gatewayCommissionAmount:
					parseFloat(row['Gateway Commission Amount']) || 0,
				twlmBearingItems: parseFloat(row['TWLM Bearing Items']) || 0,
				twlmTotalBearing: parseFloat(row['TWLM Total Bearing']) || 0,
				twlmProfit: parseFloat(row['TWLM Profit']) || 0,
				restaurantProfit: parseFloat(row['Restaurant Profit']) || 0,
				restaurantIBAN: row['Restaurant IBAN'],
				restaurantCRName: row['Restaurant CR Name'],
				restaurantBIC: row['Restaurant BIC'],
				orderStatus: row['Order Status'],
			};
		});
	};

	// Validation function
	const validateCalculations = (data) => {
		const errors = [];

		data.forEach((row, index) => {
			// Validate TWLM Commission calculation
			const expectedTwlmCommission =
				(row.revenue * row.twlmCommissionPercent) / 100;
			if (Math.abs(expectedTwlmCommission - row.twlmCommissionAmount) > 0.01) {
				errors.push({
					row: index + 1,
					type: 'Commission Calculation Error',
					field: 'TWLM Commission Amount',
					expected: expectedTwlmCommission.toFixed(2),
					actual: row.twlmCommissionAmount.toFixed(2),
				});
			}

			// Validate Gateway Commission calculation
			const expectedGatewayCommission =
				(row.revenue * row.gatewayCommissionPercent) / 100;
			if (
				Math.abs(expectedGatewayCommission - row.gatewayCommissionAmount) > 0.01
			) {
				errors.push({
					row: index + 1,
					type: 'Gateway Commission Error',
					field: 'Gateway Commission Amount',
					expected: expectedGatewayCommission.toFixed(2),
					actual: row.gatewayCommissionAmount.toFixed(2),
				});
			}

			// Validate Total After TWLM Fee
			const expectedTotal = row.revenue + row.twlmExtraFee;
			if (Math.abs(expectedTotal - row.totalAfterTwlmFee) > 0.01) {
				errors.push({
					row: index + 1,
					type: 'Total Calculation Error',
					field: 'Total After TWLM Fee',
					expected: expectedTotal.toFixed(2),
					actual: row.totalAfterTwlmFee.toFixed(2),
				});
			}

			// Profit reconciliation
			const charges =
				(row.gatewayCommissionAmount || 0) +
				(row.twlmCommissionAmount || 0) +
				(row.promoCodeBearing || 0) +
				(row.twlmTotalBearing || 0) +
				(row.twlmBearingItems || 0);
			const expectedProfitSum = (row.totalAfterTwlmFee || 0) - charges;
			const actualProfitSum =
				(row.twlmProfit || 0) + (row.restaurantProfit || 0);
			if (Math.abs(expectedProfitSum - actualProfitSum) > 0.05) {
				errors.push({
					row: index + 1,
					type: 'Profit Reconciliation Error',
					field: 'TWLM Profit + Restaurant Profit',
					expected: expectedProfitSum.toFixed(2),
					actual: actualProfitSum.toFixed(2),
				});
			}
		});

		return errors;
	};

	// Calculate key metrics (limit to last 90 days based on latest order date)
	const metrics = useMemo(() => {
		if (data.length === 0) return {};

		const dates = data.map((r) => r.orderDate).filter(Boolean);
		const latestDate =
			dates.length > 0 ? new Date(Math.max(...dates)) : new Date();
		const startDate = new Date(latestDate);
		startDate.setDate(startDate.getDate() - 90);
		const data90 = data.filter(
			(r) =>
				r.orderDate && r.orderDate >= startDate && r.orderDate <= latestDate
		);

		const totalRevenue = data90.reduce((sum, row) => sum + row.revenue, 0);
		const totalTwlmProfit = data90.reduce(
			(sum, row) => sum + row.twlmProfit,
			0
		);
		const totalRestaurantProfit = data90.reduce(
			(sum, row) => sum + row.restaurantProfit,
			0
		);
		const totalOrders = data90.length;
		const uniqueRestaurants = new Set(data90.map((row) => row.restaurantName))
			.size;
		const uniqueCustomers = new Set(data90.map((row) => row.customerName)).size;

		// Calculate monthly trends
		const monthlyData = {};
		data90.forEach((row) => {
			if (row.orderDate) {
				const month = row.orderDate.toLocaleString('en', {
					year: 'numeric',
					month: '2-digit',
				});
				if (!monthlyData[month]) {
					monthlyData[month] = { revenue: 0, profit: 0, orders: 0 };
				}
				monthlyData[month].revenue += row.revenue;
				monthlyData[month].profit += row.twlmProfit;
				monthlyData[month].orders += 1;
			}
		});

		const monthlyTrend = Object.entries(monthlyData)
			.map(([month, values]) => ({
				month,
				revenue: values.revenue,
				profit: values.profit,
				orders: values.orders,
			}))
			.sort((a, b) => a.month.localeCompare(b.month));

		// Restaurant performance
		const restaurantPerformance = {};
		data90.forEach((row) => {
			if (row.restaurantName) {
				// Only process rows with restaurant names
				if (!restaurantPerformance[row.restaurantName]) {
					restaurantPerformance[row.restaurantName] = {
						revenue: 0,
						profit: 0,
						orders: 0,
					};
				}
				restaurantPerformance[row.restaurantName].revenue += row.revenue;
				restaurantPerformance[row.restaurantName].profit += row.twlmProfit;
				restaurantPerformance[row.restaurantName].orders += 1;
			}
		});

		const topRestaurants = Object.entries(restaurantPerformance)
			.map(([name, data]) => ({ name, ...data }))
			.sort((a, b) => b.revenue - a.revenue)
			.slice(0, 10);

		// Debug logging
		console.log('Restaurant Performance Debug:', {
			data90Length: data90.length,
			restaurantPerformanceKeys: Object.keys(restaurantPerformance),
			topRestaurantsLength: topRestaurants.length,
			topRestaurants: topRestaurants.slice(0, 3),
		});

		// Growth metrics (MoM and 3-month CAGR proxy)
		let momRevenueGrowth = 0;
		let momProfitGrowth = 0;
		let cagr3 = 0;
		if (monthlyTrend.length >= 2) {
			const last = monthlyTrend[monthlyTrend.length - 1];
			const prev = monthlyTrend[monthlyTrend.length - 2];
			momRevenueGrowth = prev.revenue
				? ((last.revenue - prev.revenue) / prev.revenue) * 100
				: 0;
			momProfitGrowth = prev.profit
				? ((last.profit - prev.profit) / prev.profit) * 100
				: 0;
		}
		if (monthlyTrend.length >= 3) {
			const first = monthlyTrend[monthlyTrend.length - 3];
			const last = monthlyTrend[monthlyTrend.length - 1];
			cagr3 =
				first.revenue > 0
					? ((last.revenue / first.revenue) ** (1 / 2) - 1) * 100
					: 0;
		}

		return {
			totalRevenue,
			totalTwlmProfit,
			totalRestaurantProfit,
			totalOrders,
			uniqueRestaurants,
			uniqueCustomers,
			monthlyTrend,
			topRestaurants,
			avgOrderValue: totalRevenue / totalOrders || 0,
			profitMargin: (totalTwlmProfit / totalRevenue) * 100 || 0,
			momRevenueGrowth,
			momProfitGrowth,
			cagr3,
			windowStart: startDate,
			windowEnd: latestDate,
		};
	}, [data]);

	const formatCurrency = (value) => {
		return new Intl.NumberFormat('ar-SA', {
			style: 'currency',
			currency: 'SAR',
		}).format(value);
	};

	const COLORS = ['#029094', '#00C49F', '#FFBB28', '#800001', '#8884D8'];

	if (data.length === 0) {
		return (
			<div
				className="min-h-screen p-6"
				style={{ background: 'linear-gradient(135deg, #ffffff, #e6f7f7)' }}
			>
				<div className="max-w-4xl mx-auto">
					<div className="text-center mb-8">
						<h1
							className="text-4xl font-bold mb-4"
							style={{ color: BRAND.black }}
						>
							TWLM Sales Analytics Dashboard
						</h1>
						<p className="text-xl text-gray-600">
							تحليل بيانات المبيعات لآخر 90 يوم
						</p>
					</div>

					<div className="bg-white rounded-lg shadow-xl p-8">
						<div className="text-center">
							<Upload
								className="w-16 h-16 mx-auto mb-4"
								style={{ color: BRAND.primary }}
							/>
							<h3 className="text-2xl font-semibold text-gray-700 mb-4">
								Upload Your Excel File
							</h3>
							<p className="text-gray-500 mb-6">
								قم برفع ملف الإكسل الخاص ببيانات المبيعات
							</p>

							<label
								className="text-white px-8 py-3 rounded-lg cursor-pointer inline-flex items-center gap-2 transition-colors"
								style={{ backgroundColor: BRAND.primary }}
							>
								<FileSpreadsheet className="w-5 h-5" />
								اختر ملف الإكسل
								<input
									type="file"
									accept=".xlsx,.xls"
									onChange={handleFileUpload}
									className="hidden"
									disabled={isLoading}
								/>
							</label>

							{isLoading && (
								<div className="mt-4">
									<div
										className="animate-spin rounded-full h-8 w-8 border-b-2 mx-auto"
										style={{ borderColor: BRAND.primary }}
									></div>
									<p className="text-gray-500 mt-2">جاري معالجة البيانات...</p>
								</div>
							)}
						</div>
					</div>
				</div>
			</div>
		);
	}

	return (
		<div
			className="min-h-screen p-6"
			style={{ background: 'linear-gradient(135deg, #ffffff, #e6f7f7)' }}
		>
			<div className="max-w-7xl mx-auto">
				<div className="text-center mb-8">
					<h1
						className="text-4xl font-bold mb-2"
						style={{ color: BRAND.black }}
					>
						TWLM Performance Dashboard
					</h1>
					<p className="text-gray-600">
						تحليل شامل لأداء الشركة خلال آخر 3 أشهر
					</p>
					<p className="text-sm text-gray-500 mt-1">
						الفترة: {new Date(metrics.windowStart).toLocaleDateString('ar-SA')}{' '}
						- {new Date(metrics.windowEnd).toLocaleDateString('ar-SA')}
					</p>
				</div>

				{/* Navigation Tabs */}
				<div className="bg-white rounded-lg shadow-lg mb-6">
					<div className="flex border-b">
						{[
							{ id: 'overview', name: 'نظرة عامة', icon: TrendingUp },
							{ id: 'trends', name: 'الاتجاهات', icon: LineChart },
							{
								id: 'validation',
								name: 'التحقق',
								icon:
									validationResults.length > 0 ? AlertTriangle : CheckCircle,
							},
							{ id: 'restaurants', name: 'المطاعم', icon: Store },
						].map((tab) => (
							<button
								key={tab.id}
								onClick={() => setActiveTab(tab.id)}
								className={`flex-1 px-6 py-4 text-center font-medium transition-colors flex items-center justify-center gap-2 ${
									activeTab === tab.id
										? 'bg-blue-50 text-blue-600 border-b-2 border-blue-600'
										: 'text-gray-500 hover:text-gray-700'
								}`}
							>
								<tab.icon className="w-5 h-5" />
								{tab.name}
							</button>
						))}
					</div>
				</div>

				{/* Overview Tab */}
				{activeTab === 'overview' && (
					<div className="space-y-6">
						{/* Key Metrics */}
						<div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
							<div className="bg-white p-6 rounded-lg shadow-lg">
								<div className="flex items-center justify-between">
									<div>
										<p className="text-sm font-medium text-gray-600">
											إجمالي الإيرادات
										</p>
										<p
											className="text-2xl font-bold"
											style={{ color: BRAND.primary }}
										>
											{formatCurrency(metrics.totalRevenue)}
										</p>
									</div>
									<DollarSign
										className="w-8 h-8"
										style={{ color: BRAND.primary }}
									/>
								</div>
							</div>

							<div className="bg-white p-6 rounded-lg shadow-lg">
								<div className="flex items-center justify-between">
									<div>
										<p className="text-sm font-medium text-gray-600">
											أرباح TWLM
										</p>
										<p
											className="text-2xl font-bold"
											style={{ color: BRAND.accent }}
										>
											{formatCurrency(metrics.totalTwlmProfit)}
										</p>
									</div>
									<TrendingUp
										className="w-8 h-8"
										style={{ color: BRAND.accent }}
									/>
								</div>
							</div>

							<div className="bg-white p-6 rounded-lg shadow-lg">
								<div className="flex items-center justify-between">
									<div>
										<p className="text-sm font-medium text-gray-600">
											إجمالي الطلبات
										</p>
										<p
											className="text-2xl font-bold"
											style={{ color: BRAND.primary }}
										>
											{metrics.totalOrders.toLocaleString()}
										</p>
									</div>
									<Calendar
										className="w-8 h-8"
										style={{ color: BRAND.primary }}
									/>
								</div>
							</div>

							<div className="bg-white p-6 rounded-lg shadow-lg">
								<div className="flex items-center justify-between">
									<div>
										<p className="text-sm font-medium text-gray-600">
											هامش الربح
										</p>
										<p
											className="text-2xl font-bold"
											style={{ color: BRAND.accent }}
										>
											{metrics.profitMargin.toFixed(1)}%
										</p>
									</div>
									<TrendingUp
										className="w-8 h-8"
										style={{ color: BRAND.accent }}
									/>
								</div>
							</div>
						</div>

						{/* Additional Metrics */}
						<div className="grid grid-cols-1 md:grid-cols-3 gap-6">
							<div className="bg-white p-6 rounded-lg shadow-lg text-center">
								<Users
									className="w-12 h-12 mx-auto mb-2"
									style={{ color: BRAND.accent }}
								/>
								<p className="text-sm font-medium text-gray-600">عدد العملاء</p>
								<p
									className="text-xl font-bold"
									style={{ color: BRAND.accent }}
								>
									{metrics.uniqueCustomers}
								</p>
							</div>

							<div className="bg-white p-6 rounded-lg shadow-lg text-center">
								<Store
									className="w-12 h-12 mx-auto mb-2"
									style={{ color: BRAND.primary }}
								/>
								<p className="text-sm font-medium text-gray-600">عدد المطاعم</p>
								<p
									className="text-xl font-bold"
									style={{ color: BRAND.primary }}
								>
									{metrics.uniqueRestaurants}
								</p>
							</div>

							<div className="bg-white p-6 rounded-lg shadow-lg text-center">
								<DollarSign
									className="w-12 h-12 mx-auto mb-2"
									style={{ color: BRAND.accent }}
								/>
								<p className="text-sm font-medium text-gray-600">
									متوسط قيمة الطلب
								</p>
								<p
									className="text-xl font-bold"
									style={{ color: BRAND.accent }}
								>
									{formatCurrency(metrics.avgOrderValue)}
								</p>
							</div>
						</div>

						{/* Growth Metrics */}
						<div className="grid grid-cols-1 md:grid-cols-3 gap-6 mt-6">
							<div className="bg-white p-6 rounded-lg shadow-lg text-center">
								<p className="text-sm font-medium text-gray-600">
									نمو الإيرادات (شهري)
								</p>
								<p
									className="text-2xl font-bold"
									style={{
										color:
											metrics.momRevenueGrowth >= 0
												? BRAND.primary
												: BRAND.accent,
									}}
								>
									{metrics.momRevenueGrowth?.toFixed(1)}%
								</p>
							</div>
							<div className="bg-white p-6 rounded-lg shadow-lg text-center">
								<p className="text-sm font-medium text-gray-600">
									نمو الأرباح (شهري)
								</p>
								<p
									className="text-2xl font-bold"
									style={{
										color:
											metrics.momProfitGrowth >= 0
												? BRAND.primary
												: BRAND.accent,
									}}
								>
									{metrics.momProfitGrowth?.toFixed(1)}%
								</p>
							</div>
							<div className="bg-white p-6 rounded-lg shadow-lg text-center">
								<p className="text-sm font-medium text-gray-600">
									CAGR آخر 3 أشهر (إيرادات)
								</p>
								<p
									className="text-2xl font-bold"
									style={{
										color: metrics.cagr3 >= 0 ? BRAND.primary : BRAND.accent,
									}}
								>
									{metrics.cagr3?.toFixed(1)}%
								</p>
							</div>
						</div>
					</div>
				)}

				{/* Trends Tab */}
				{activeTab === 'trends' && (
					<div className="space-y-6">
						<div className="bg-white p-6 rounded-lg shadow-lg">
							<h3 className="text-xl font-semibold mb-4 text-gray-600">
								اتجاه الإيرادات والأرباح الشهري
							</h3>
							<ResponsiveContainer width="100%" height={400}>
								<AreaChart data={metrics.monthlyTrend}>
									<CartesianGrid strokeDasharray="3 3" />
									<XAxis dataKey="month" />
									<YAxis />
									<Tooltip formatter={(value) => formatCurrency(value)} />
									<Legend />
									<Area
										type="monotone"
										dataKey="revenue"
										stackId="1"
										stroke={BRAND.primary}
										fill={BRAND.primary}
										name="الإيرادات"
									/>
									<Area
										type="monotone"
										dataKey="profit"
										stackId="1"
										stroke={BRAND.accent}
										fill={BRAND.accent}
										name="الأرباح"
									/>
								</AreaChart>
							</ResponsiveContainer>
						</div>

						<div className="bg-white p-6 rounded-lg shadow-lg">
							<h3 className="text-xl font-semibold mb-4 text-gray-600">
								عدد الطلبات الشهري
							</h3>
							<ResponsiveContainer width="100%" height={300}>
								<BarChart data={metrics.monthlyTrend}>
									<CartesianGrid strokeDasharray="3 3" />
									<XAxis dataKey="month" />
									<YAxis />
									<Tooltip />
									<Bar
										dataKey="orders"
										fill={BRAND.primary}
										name="عدد الطلبات"
									/>
								</BarChart>
							</ResponsiveContainer>
						</div>
					</div>
				)}

				{/* Validation Tab */}
				{activeTab === 'validation' && (
					<div className="bg-white p-6 rounded-lg shadow-lg">
						<h3 className="text-xl font-semibold mb-4 flex items-center gap-2">
							{validationResults.length > 0 ? (
								<AlertTriangle
									className="w-6 h-6"
									style={{ color: BRAND.accent }}
								/>
							) : (
								<CheckCircle
									className="w-6 h-6"
									style={{ color: BRAND.primary }}
								/>
							)}
							نتائج التحقق من صحة الحسابات
						</h3>

						{validationResults.length === 0 ? (
							<div className="text-center py-8">
								<CheckCircle
									className="w-16 h-16 mx-auto mb-4"
									style={{ color: BRAND.primary }}
								/>
								<p className="text-lg text-green-600">جميع الحسابات صحيحة!</p>
								<p className="text-gray-500">
									لم يتم العثور على أي أخطاء في الحسابات
								</p>
							</div>
						) : (
							<div className="space-y-4">
								<div className="bg-red-50 border border-red-200 rounded-lg p-4">
									<p className="text-red-800 font-medium">
										تم العثور على {validationResults.length} خطأ في الحسابات
									</p>
								</div>

								<div>
									<button
										onClick={() => exportValidationCSV(validationResults)}
										className="text-white px-4 py-2 rounded-lg"
										style={{ backgroundColor: BRAND.accent }}
									>
										تصدير الأخطاء CSV
									</button>
								</div>

								<div className="overflow-x-auto">
									<table className="min-w-full divide-y divide-gray-200">
										<thead className="bg-gray-50">
											<tr>
												<th className="px-6 py-3 text-right text-xs font-medium text-gray-500 uppercase">
													الصف
												</th>
												<th className="px-6 py-3 text-right text-xs font-medium text-gray-500 uppercase">
													نوع الخطأ
												</th>
												<th className="px-6 py-3 text-right text-xs font-medium text-gray-500 uppercase">
													الحقل
												</th>
												<th className="px-6 py-3 text-right text-xs font-medium text-gray-500 uppercase">
													القيمة المتوقعة
												</th>
												<th className="px-6 py-3 text-right text-xs font-medium text-gray-500 uppercase">
													القيمة الفعلية
												</th>
											</tr>
										</thead>
										<tbody className="divide-y divide-gray-200">
											{validationResults.map((error, index) => (
												<tr key={index} className="hover:bg-gray-50">
													<td className="px-6 py-4 whitespace-nowrap text-sm text-gray-900">
														{error.row}
													</td>
													<td className="px-6 py-4 whitespace-nowrap text-sm text-red-600">
														{error.type}
													</td>
													<td className="px-6 py-4 whitespace-nowrap text-sm text-gray-900">
														{error.field}
													</td>
													<td className="px-6 py-4 whitespace-nowrap text-sm text-green-600">
														{error.expected}
													</td>
													<td className="px-6 py-4 whitespace-nowrap text-sm text-red-600">
														{error.actual}
													</td>
												</tr>
											))}
										</tbody>
									</table>
								</div>
							</div>
						)}
					</div>
				)}

				{/* Restaurants Tab */}
				{activeTab === 'restaurants' && (
					<div className="space-y-6">
						<div className="bg-white p-6 rounded-lg shadow-lg">
							<h3 className="text-xl font-semibold mb-4 text-gray-600">
								أداء أفضل 10 مطاعم
							</h3>
							{metrics.topRestaurants && metrics.topRestaurants.length > 0 ? (
								<>
									<ResponsiveContainer width="100%" height={400}>
										<BarChart data={metrics.topRestaurants}>
											<CartesianGrid strokeDasharray="3 3" />
											<XAxis
												dataKey="name"
												angle={-45}
												textAnchor="end"
												height={100}
											/>
											<YAxis />
											<Tooltip formatter={(value) => formatCurrency(value)} />
											<Legend />
											<Bar
												dataKey="revenue"
												fill={BRAND.primary}
												name="الإيرادات"
											/>
										</BarChart>
									</ResponsiveContainer>
								</>
							) : (
								<div className="text-center py-8">
									<p className="text-gray-500">لا توجد بيانات مطاعم متاحة</p>
									<p className="text-sm text-gray-400 mt-2">
										تأكد من رفع ملف الإكسل الصحيح
									</p>
									{/* Debug info */}
									<div className="mt-4 p-4 bg-gray-100 rounded text-xs">
										<p className="font-semibold">Debug Info:</p>
										<p>
											topRestaurants exists:{' '}
											{metrics.topRestaurants ? 'Yes' : 'No'}
										</p>
										<p>
											topRestaurants length:{' '}
											{metrics.topRestaurants?.length || 0}
										</p>
										<p>Data length: {data.length}</p>
									</div>
								</div>
							)}
						</div>

						<div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
							<div className="bg-white p-6 rounded-lg shadow-lg">
								<h3 className="text-xl font-semibold mb-4 text-gray-600">
									توزيع الإيرادات حسب المطعم
								</h3>
								<ResponsiveContainer width="100%" height={300}>
									<PieChart>
										<Pie
											data={metrics.topRestaurants.slice(0, 5)}
											cx="50%"
											cy="50%"
											labelLine={false}
											label={({ name, percent }) =>
												`${name} ${(percent * 100).toFixed(0)}%`
											}
											outerRadius={80}
											fill={BRAND.primary}
											dataKey="revenue"
										>
											{metrics.topRestaurants
												.slice(0, 5)
												.map((entry, index) => (
													<Cell
														key={`cell-${index}`}
														fill={COLORS[index % COLORS.length]}
													/>
												))}
										</Pie>
										<Tooltip formatter={(value) => formatCurrency(value)} />
									</PieChart>
								</ResponsiveContainer>
							</div>

							<div className="bg-white p-6 rounded-lg shadow-lg">
								<h3 className="text-xl font-semibold mb-4 text-gray-600">
									إحصائيات المطاعم
								</h3>
								<div className="space-y-4">
									{metrics.topRestaurants
										.slice(0, 5)
										.map((restaurant, index) => (
											<div
												key={index}
												className="flex justify-between items-center p-3 bg-gray-50 rounded"
											>
												<div>
													<p className="font-medium">{restaurant.name}</p>
													<p className="text-sm text-gray-500">
														{restaurant.orders} طلب
													</p>
												</div>
												<div className="text-right">
													<p className="font-bold">
														{formatCurrency(restaurant.revenue)}
													</p>
													<p className="text-sm text-gray-500">
														متوسط:{' '}
														{formatCurrency(
															restaurant.revenue / restaurant.orders
														)}
													</p>
												</div>
											</div>
										))}
								</div>
							</div>
						</div>
					</div>
				)}

				{/* Export Section */}

				<button
					onClick={() => window.print()}
					className="text-white px-6 py-2 rounded-lg transition-colors mt-6"
					style={{ backgroundColor: BRAND.primary }}
				>
					طباعة التقرير
				</button>
			</div>
		</div>
	);

	function exportValidationCSV(rows) {
		const headers = ['Row', 'Type', 'Field', 'Expected', 'Actual'];
		const csv = [headers.join(',')]
			.concat(
				rows.map((r) =>
					[r.row, r.type, r.field, r.expected, r.actual]
						.map((v) => `"${String(v).replaceAll('"', '""')}"`)
						.join(',')
				)
			)
			.join('\n');
		const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
		const url = URL.createObjectURL(blob);
		const link = document.createElement('a');
		link.href = url;
		link.download = `twlm_validation_errors_${Date.now()}.csv`;
		link.click();
		URL.revokeObjectURL(url);
	}
};

export default TWLMDashboard;
