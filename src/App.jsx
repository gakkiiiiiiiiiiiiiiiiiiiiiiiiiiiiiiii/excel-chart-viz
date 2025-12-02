import React, { useState, useEffect, useRef } from 'react';
import * as XLSX from 'xlsx'; // 直接导入
import * as echarts from 'echarts'; // 直接导入
import {
	Upload,
	FileSpreadsheet,
	BarChart3,
	LineChart,
	PieChart,
	ScatterChart,
	Settings,
	Table as TableIcon,
	Download,
	X,
} from 'lucide-react';

const App = () => {
	const [rawFile, setRawFile] = useState(null);
	const [parsedData, setParsedData] = useState(null);
	const [chartConfig, setChartConfig] = useState({
		type: 'bar', // bar, line, pie, scatter
		transpose: false,
		stacked: false,
	});
	const [loading, setLoading] = useState(false);
	const chartRef = useRef(null);
	const chartInstance = useRef(null);

	// 初始化及更新图表
	useEffect(() => {
		if (!parsedData || !chartRef.current) return;

		if (!chartInstance.current) {
			chartInstance.current = echarts.init(chartRef.current);
			window.addEventListener('resize', () => chartInstance.current.resize());
		}

		const option = generateChartOption();
		chartInstance.current.setOption(option, true); // true = 不合并，重置

		// 清理函数
		return () => {
			window.removeEventListener('resize', () => chartInstance.current?.resize());
			chartInstance.current?.dispose();
			chartInstance.current = null;
		};
	}, [parsedData, chartConfig]);

	const handleFileUpload = async (file) => {
		setLoading(true);
		setRawFile(file);

		const reader = new FileReader();
		reader.onload = (e) => {
			try {
				const data = new Uint8Array(e.target.result);
				const workbook = XLSX.read(data, { type: 'array' });
				const firstSheetName = workbook.SheetNames[0];
				const worksheet = workbook.Sheets[firstSheetName];

				// 解析数据
				const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
				processExcelData(jsonData);
			} catch (error) {
				console.error('Error parsing excel:', error);
				alert('解析 Excel 文件失败，请确保文件格式正确。');
			} finally {
				setLoading(false);
			}
		};
		reader.readAsArrayBuffer(file);
	};

	const processExcelData = (data) => {
		const cleanData = data.filter((row) => row && row.length > 0);
		if (cleanData.length < 2) {
			alert('数据行数太少，无法生成图表');
			return;
		}

		const headerRow = cleanData[0];
		const categories = [];
		const seriesData = [];
		const seriesNames = [];

		for (let i = 1; i < headerRow.length; i++) {
			seriesNames.push(headerRow[i] || `列 ${i}`);
		}

		for (let i = 1; i < cleanData.length; i++) {
			const row = cleanData[i];
			const categoryName = row[0] || `行 ${i}`;
			categories.push(categoryName);

			const rowValues = [];
			for (let j = 1; j < headerRow.length; j++) {
				rowValues.push(row[j] || 0);
			}
			seriesData.push(rowValues);
		}

		setParsedData({ categories, seriesNames, data: seriesData });
	};

	const generateChartOption = () => {
		if (!parsedData) return {};

		const { categories, seriesNames, data } = parsedData;
		const { type, transpose, stacked } = chartConfig;

		let finalXAxis = transpose ? seriesNames : categories;
		let finalLegend = transpose ? categories : seriesNames;
		let finalSeries = [];

		if (type === 'pie') {
			const pieData = categories.map((cat, idx) => {
				const sum = data[idx].reduce((a, b) => Number(a) + Number(b), 0);
				return { value: sum, name: cat };
			});

			finalSeries = [
				{
					name: '总计',
					type: 'pie',
					radius: '50%',
					data: pieData,
					emphasis: { itemStyle: { shadowBlur: 10, shadowOffsetX: 0, shadowColor: 'rgba(0, 0, 0, 0.5)' } },
				},
			];

			return {
				tooltip: { trigger: 'item' },
				legend: { orient: 'vertical', left: 'left' },
				series: finalSeries,
			};
		}

		if (transpose) {
			finalSeries = categories.map((catName, catIdx) => ({
				name: catName,
				type: type === 'scatter' ? 'scatter' : type === 'line' ? 'line' : 'bar',
				stack: stacked ? 'total' : undefined,
				data: data[catIdx].map((val) => Number(val)),
				smooth: true,
			}));
		} else {
			finalSeries = seriesNames.map((seriesName, seriesIdx) => ({
				name: seriesName,
				type: type === 'scatter' ? 'scatter' : type === 'line' ? 'line' : 'bar',
				stack: stacked ? 'total' : undefined,
				data: categories.map((_, catIdx) => Number(data[catIdx][seriesIdx])),
				smooth: true,
			}));
		}

		return {
			tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
			legend: { data: finalLegend, top: 0, type: 'scroll' },
			grid: { left: '3%', right: '4%', bottom: '3%', containLabel: true, top: 40 },
			xAxis: { type: 'category', data: finalXAxis, axisLabel: { interval: 0 } },
			yAxis: { type: 'value' },
			series: finalSeries,
		};
	};

	const downloadExample = () => {
		const csvContent =
			'data:text/csv;charset=utf-8,\ufeff姓名,9月,10月,11月\n丽玉,54025,58240,32683\n苗苗姐,48450,50561,28538\n婷婷,13453,21679,14222';
		const encodedUri = encodeURI(csvContent);
		const link = document.createElement('a');
		link.setAttribute('href', encodedUri);
		link.setAttribute('download', 'data_template.csv');
		document.body.appendChild(link);
		link.click();
		document.body.removeChild(link);
	};

	return (
		<div className="min-h-screen bg-gray-50 flex flex-col font-sans text-gray-800">
			<header className="bg-white border-b border-gray-200 px-6 py-4 flex items-center justify-between shadow-sm z-10">
				<div className="flex items-center gap-3">
					<div className="bg-blue-600 p-2 rounded-lg text-white">
						<BarChart3 size={24} />
					</div>
					<h1 className="text-xl font-bold text-gray-800">Excel 数据可视化转换器</h1>
				</div>
				<button
					onClick={downloadExample}
					className="text-sm text-blue-600 hover:text-blue-800 flex items-center gap-1 font-medium"
				>
					<Download size={16} /> 下载示例模版
				</button>
			</header>

			<main className="flex-1 p-6 flex flex-col lg:flex-row gap-6 overflow-hidden">
				<aside className="w-full lg:w-80 flex flex-col gap-6 shrink-0">
					<div className="bg-white p-5 rounded-xl shadow-sm border border-gray-200">
						<h2 className="text-sm font-semibold text-gray-500 uppercase tracking-wider mb-4 flex items-center gap-2">
							<FileSpreadsheet size={16} /> 数据源
						</h2>
						{!parsedData ? (
							<div className="border-2 border-dashed border-gray-300 rounded-xl p-8 flex flex-col items-center justify-center text-center hover:bg-blue-50 hover:border-blue-400 transition-colors cursor-pointer group relative">
								<input
									type="file"
									accept=".xlsx, .xls, .csv"
									onChange={(e) => e.target.files[0] && handleFileUpload(e.target.files[0])}
									className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
								/>
								<div className="w-12 h-12 bg-blue-100 text-blue-600 rounded-full flex items-center justify-center mb-3 group-hover:scale-110 transition-transform">
									<Upload size={24} />
								</div>
								<p className="text-sm font-medium text-gray-700">点击或拖拽上传 Excel</p>
							</div>
						) : (
							<div className="bg-blue-50 border border-blue-100 rounded-lg p-4 flex items-center justify-between">
								<div className="flex items-center gap-3 overflow-hidden">
									<div className="bg-green-500 text-white p-2 rounded-md shrink-0">
										<FileSpreadsheet size={20} />
									</div>
									<div className="truncate">
										<p className="text-sm font-medium text-gray-900 truncate">{rawFile?.name}</p>
										<p className="text-xs text-gray-500">{parsedData.categories.length} 行数据</p>
									</div>
								</div>
								<button
									onClick={() => {
										setParsedData(null);
										setRawFile(null);
									}}
									className="text-gray-400 hover:text-red-500 transition-colors p-1"
								>
									<X size={18} />
								</button>
							</div>
						)}
					</div>
					<div
						className={`bg-white p-5 rounded-xl shadow-sm border border-gray-200 flex-1 flex flex-col ${
							!parsedData ? 'opacity-50 pointer-events-none grayscale' : ''
						}`}
					>
						<h2 className="text-sm font-semibold text-gray-500 uppercase tracking-wider mb-4 flex items-center gap-2">
							<Settings size={16} /> 图表设置
						</h2>
						<div className="space-y-6">
							<div>
								<label className="text-xs font-medium text-gray-700 mb-2 block">图表类型</label>
								<div className="grid grid-cols-4 gap-2">
									{[
										{ id: 'bar', icon: BarChart3, label: '柱状图' },
										{ id: 'line', icon: LineChart, label: '折线图' },
										{ id: 'pie', icon: PieChart, label: '饼图' },
										{ id: 'scatter', icon: ScatterChart, label: '散点' },
									].map((type) => (
										<button
											key={type.id}
											onClick={() => setChartConfig({ ...chartConfig, type: type.id })}
											className={`flex flex-col items-center justify-center p-2 rounded-lg border transition-all ${
												chartConfig.type === type.id
													? 'bg-blue-600 border-blue-600 text-white shadow-md'
													: 'border-gray-200 hover:border-blue-300 hover:bg-gray-50 text-gray-600'
											}`}
										>
											<type.icon size={20} className="mb-1" /> <span className="text-[10px]">{type.label}</span>
										</button>
									))}
								</div>
							</div>
							<div className="space-y-3">
								<label className="flex items-center justify-between cursor-pointer group">
									<span className="text-sm text-gray-700 group-hover:text-blue-600 transition-colors">行列转置</span>
									<div
										onClick={() => setChartConfig((prev) => ({ ...prev, transpose: !prev.transpose }))}
										className={`w-11 h-6 flex items-center rounded-full p-1 transition-colors duration-300 ${
											chartConfig.transpose ? 'bg-blue-600' : 'bg-gray-300'
										}`}
									>
										<div
											className={`bg-white w-4 h-4 rounded-full shadow-md transform transition-transform duration-300 ${
												chartConfig.transpose ? 'translate-x-5' : ''
											}`}
										/>
									</div>
								</label>
								<label className="flex items-center justify-between cursor-pointer group">
									<span className="text-sm text-gray-700 group-hover:text-blue-600 transition-colors">堆叠数据</span>
									<div
										onClick={() => setChartConfig((prev) => ({ ...prev, stacked: !prev.stacked }))}
										className={`w-11 h-6 flex items-center rounded-full p-1 transition-colors duration-300 ${
											chartConfig.stacked ? 'bg-blue-600' : 'bg-gray-300'
										}`}
									>
										<div
											className={`bg-white w-4 h-4 rounded-full shadow-md transform transition-transform duration-300 ${
												chartConfig.stacked ? 'translate-x-5' : ''
											}`}
										/>
									</div>
								</label>
							</div>
						</div>
					</div>
				</aside>
				<section className="flex-1 flex flex-col gap-6 min-w-0">
					<div className="bg-white rounded-xl shadow-sm border border-gray-200 p-1 flex flex-col h-[500px] relative">
						{parsedData ? (
							<div ref={chartRef} className="w-full h-full rounded-lg overflow-hidden" />
						) : (
							<div className="w-full h-full flex flex-col items-center justify-center text-gray-300 bg-gray-50/50 rounded-lg">
								<BarChart3 size={64} className="mb-4 opacity-20" />
								<p className="text-lg font-medium opacity-40">请先上传 Excel 数据文件</p>
							</div>
						)}
					</div>
					{parsedData && (
						<div className="bg-white rounded-xl shadow-sm border border-gray-200 flex-1 overflow-hidden flex flex-col max-h-[400px]">
							<div className="px-6 py-3 border-b border-gray-100 bg-gray-50 flex items-center gap-2">
								<TableIcon size={16} className="text-gray-500" />
								<h3 className="text-sm font-semibold text-gray-700">数据预览</h3>
							</div>
							<div className="overflow-auto p-0">
								<table className="w-full text-sm text-left text-gray-600">
									<thead className="text-xs text-gray-700 uppercase bg-gray-50 sticky top-0 z-10">
										<tr>
											<th className="px-6 py-3 border-b font-bold bg-gray-100">姓名 / 类别</th>
											{parsedData.seriesNames.map((name, i) => (
												<th key={i} className="px-6 py-3 border-b font-bold bg-gray-100">
													{name}
												</th>
											))}
										</tr>
									</thead>
									<tbody>
										{parsedData.categories.map((cat, rowIdx) => (
											<tr key={rowIdx} className="bg-white border-b hover:bg-blue-50 transition-colors">
												<td className="px-6 py-3 font-medium text-gray-900 border-r border-gray-100">{cat}</td>
												{parsedData.seriesNames.map((_, colIdx) => (
													<td key={colIdx} className="px-6 py-3 tabular-nums">
														{parsedData.data[rowIdx][colIdx]}
													</td>
												))}
											</tr>
										))}
									</tbody>
								</table>
							</div>
						</div>
					)}
				</section>
			</main>
		</div>
	);
};

export default App;
