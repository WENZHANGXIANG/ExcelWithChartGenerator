import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xddf.usermodel.*;
import org.apache.poi.xssf.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xddf.usermodel.chart.*;
import org.openxmlformats.schemas.drawingml.x2006.chart.*;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;

public class ExcelWithChartGenerator {

    public static void main(String[] args) {
        // 1. 创建 XSSFWorkbook（只能用 XSSF，HSSF不支持图表）
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            XSSFSheet sheet = workbook.createSheet("销售数据");

            // 2. 准备数据
            String[] categories = {"1月", "2月", "3月", "4月", "5月", "6月"};
            Double[] values = {120.5, 150.0, 170.0, 210.0, 190.0, 230.0};

            // 3. 写入表头
            Row headerRow = sheet.createRow(0);
            headerRow.createCell(0).setCellValue("月份");
            headerRow.createCell(1).setCellValue("销售额");
            headerRow.createCell(2).setCellValue("月份2");
            headerRow.createCell(3).setCellValue("销售额2");

            // 4. 写入数据（从第1行索引开始，即第2行）
            // 为了演示非连续数据源，我们在A列、B列、C列、D列都写入数据
            for (int i = 0; i < categories.length; i++) {
                Row row = sheet.createRow(i + 1);
                row.createCell(0).setCellValue(categories[i]);  // A2:A7
                row.createCell(1).setCellValue(values[i]);      // B2:B7
                // C列和D列也写入数据，用于演示非连续数据源
                if (i < 3) {  // 只写入前3行（A2-A4, C2-C4）
                    row.createCell(2).setCellValue("月份" + (i + 4));  // C2:C4
                    row.createCell(3).setCellValue(values[i] + 50.0);  // D2:D4
                }
            }

            // 5. 创建绘图对象
            XSSFDrawing drawing = sheet.createDrawingPatriarch();

            // 6. 创建图表锚点（位置和大小）
            // 参数：dx1, dy1, dx2, dy2, col1, row1, col2, row2
            // 这里将图表放在第5列（E列，索引4）、第1行（索引0），大小约 8x20 单元格
            XSSFClientAnchor anchor = new XSSFClientAnchor(0, 0, 0, 0, 4, 0, 12, 20);

            // 7. 创建图表对象
            XSSFChart chart = drawing.createChart(anchor);

            // 8. 设置图表标题和图例
            chart.setTitleText("月度销售额趋势图");
            chart.setTitleOverlay(false);

            XDDFChartLegend legend = chart.getOrAddLegend();
            legend.setPosition(LegendPosition.BOTTOM);

            // 9. 创建数据源（从单元格中）
            // ============================================
            // 方法1：连续数据源（保持数据绑定，推荐使用）
            // ============================================
            // XDDFDataSource<String> catData = XDDFDataSourcesFactory.fromStringCellRange(sheet, new CellRangeAddress(1, 6, 0, 0)); // A2:A7
            // XDDFNumericalDataSource<Double> valData = XDDFDataSourcesFactory.fromNumericCellRange(sheet, new CellRangeAddress(1, 6, 1, 1)); // B2:B7
            
            // ============================================
            // 方法2：非连续数据源（使用数组，不保持数据绑定）
            // 注意：此方法创建的图表不会随单元格数据变化而自动更新
            // ============================================
            // List<CellRangeAddress> catRanges = new ArrayList<>();
            // catRanges.add(new CellRangeAddress(1, 3, 0, 0)); // A2:A4
            // catRanges.add(new CellRangeAddress(1, 3, 2, 2)); // C2:C4
            // List<String> catDataList = collectStringDataFromRanges(sheet, catRanges);
            // XDDFDataSource<String> catData = XDDFDataSourcesFactory.fromArray(catDataList.toArray(new String[0]));
            // List<CellRangeAddress> valRanges = new ArrayList<>();
            // valRanges.add(new CellRangeAddress(1, 3, 1, 1)); // B2:B4
            // valRanges.add(new CellRangeAddress(1, 3, 3, 3)); // D2:D4
            // List<Double> valDataList = collectNumericDataFromRanges(sheet, valRanges);
            // XDDFNumericalDataSource<Double> valData = XDDFDataSourcesFactory.fromArray(valDataList.toArray(new Double[0]));
            
            // ============================================
            // 方法3：非连续数据源（保持数据绑定）
            // 先使用临时数据创建图表，然后在 plot 后修改为单元格引用
            // ============================================
            // 如果需要使用非连续数据源并保持绑定，请取消下面的注释，并注释掉方法1
            List<CellRangeAddress> catRangesForBinding = new ArrayList<>();
            catRangesForBinding.add(new CellRangeAddress(1, 6, 0, 0)); // A2:A4
            // catRangesForBinding.add(new CellRangeAddress(1, 3, 2, 2)); // C2:C4
            List<CellRangeAddress> valRangesForBinding = new ArrayList<>();
            valRangesForBinding.add(new CellRangeAddress(1, 3, 1, 1)); // B2:B4
            valRangesForBinding.add(new CellRangeAddress(1, 3, 3, 3)); // D2:D4
            
            // 创建临时数据源（用于 addSeries，后续会被替换为单元格引用）
            // 
            // 问题：临时数据必须设置吗？
            // 答案：是的，必须设置。因为 addSeries() 方法需要 XDDFDataSource 对象，不能为 null 或空。
            // 
            // 优化方案：使用第一个范围作为占位符（最简单高效）
            // - 临时数据只是占位符，最终会被 plot 后的 setNonContiguousCellReferences() 方法
            //   替换为完整的非连续单元格引用
            // - 使用第一个范围可以避免收集所有数据，提高性能
            // - 即使数据点数量不同也没关系，因为最终会被替换
            
            // List<String> catDataList = collectStringDataFromRanges(sheet, catRangesForBinding);
            // XDDFDataSource<String> catData = XDDFDataSourcesFactory.fromArray(catDataList.toArray(new String[0]));
            // List<Double> valDataList = collectNumericDataFromRanges(sheet, valRangesForBinding);
            // XDDFNumericalDataSource<Double> valData = XDDFDataSourcesFactory.fromArray(valDataList.toArray(new Double[0]));
            
            XDDFDataSource<String> catData = XDDFDataSourcesFactory.fromArray(new String[0]);
            XDDFNumericalDataSource<Double> valData = XDDFDataSourcesFactory.fromArray(new Double[0]);
            // 创建折线图数据容器
            XDDFCategoryAxis xAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
            XDDFValueAxis yAxis = chart.createValueAxis(AxisPosition.LEFT);
            xAxis.setTitle("月份");
            yAxis.setTitle("销售额");
            XDDFLineChartData lineChart = (XDDFLineChartData) chart.createData(ChartTypes.LINE, xAxis, yAxis);
            // 不同数据点颜色不同
            lineChart.setVaryColors(false);

            // 添加一个数据系列
            XDDFLineChartData.Series series = (XDDFLineChartData.Series) lineChart.addSeries(catData, valData);
            String title = "销售额";
            series.setTitle(title, null);
            // 数据标签引导线显示
            series.setShowLeaderLines(false);
            // 线条样式:true平滑曲线,false折线
            series.setSmooth(false);
            // 标记点大小
            series.setMarkerSize((short) 4);
            // 标记点样式
            series.setMarkerStyle(MarkerStyle.CIRCLE);

            XDDFShapeProperties shapeProperties = series.getShapeProperties();
            if (shapeProperties == null) {
                shapeProperties = new XDDFShapeProperties();
                series.setShapeProperties(shapeProperties);
            }
            XDDFLineProperties lineProperties = shapeProperties.getLineProperties();
            if (lineProperties == null) {
                lineProperties = new XDDFLineProperties();
                if (title.contains("虚线")) {
                    // 虚线
                    lineProperties.setPresetDash(new XDDFPresetLineDash(PresetLineDash.DOT));
                }
                shapeProperties.setLineProperties(lineProperties);
                series.setLineProperties(lineProperties);
            }
            lineProperties.setWidth(2.5);
            // 设置线条端点样式
            lineProperties.setLineCap(LineCap.FLAT);

            // ============================================
            // 如果使用非连续数据源并保持绑定，设置单元格引用
            // 注意：可以在 plot 之前或之后调用
            // - plot 之前调用：图表数据结构已创建，可以提前设置（当前方式）
            // - plot 之后调用：图表完全创建后设置，更安全可靠（推荐方式）
            // 如果遇到问题，可以尝试将调用移到 plot 之后
            // ============================================
            // setNonContiguousCellReferences(chart, sheet, catRangesForBinding, valRangesForBinding); // 在 plot 之前调用

            //设置数字标签 但是会显示所有的数据如x周的数据  所以要取消掉其他的
            CTPlotArea plotArea = chart.getCTChart().getPlotArea();
            for (CTLineSer ser : plotArea.getLineChartArray(0).getSerList()) {
                CTBoolean ctBoolean = CTBoolean.Factory.newInstance();
                //取消显示标签
                ctBoolean.setVal(false);
                CTDLbls ctdLbls = ser.addNewDLbls();
                //取消显示数据值
                ctdLbls.addNewShowVal().setVal(true);
                ctdLbls.addNewNumFmt().setFormatCode("#");
                ctdLbls.setShowBubbleSize(ctBoolean);
                ctdLbls.setShowCatName(ctBoolean);
                ctdLbls.setShowLeaderLines(ctBoolean);
                ctdLbls.setShowLegendKey(ctBoolean);
                ctdLbls.setShowSerName(ctBoolean);
                ctdLbls.setShowPercent(ctBoolean);
            }
            // 设置空点跨越（不设置这个，空内容会自动设置为0）
            CTDispBlanksAs disp = CTDispBlanksAs.Factory.newInstance();
            disp.setVal(STDispBlanksAs.GAP);
            chart.getCTChart().setDispBlanksAs(disp);

            // 将数据应用到图表
            chart.plot(lineChart);
            
            // ============================================
            // 如果使用非连续数据源并保持绑定，在 plot 之后设置单元格引用（推荐）
            // 这样可以确保图表完全创建后再设置数据引用，避免被 plot 方法覆盖
            // ============================================
            // 验证数据点数量是否匹配（分类轴和数值轴的数据点数量必须一致）
            int catPointCount = catRangesForBinding.stream()
                .mapToInt(r -> (r.getLastRow() - r.getFirstRow() + 1) * (r.getLastColumn() - r.getFirstColumn() + 1))
                .sum();
            int valPointCount = valRangesForBinding.stream()
                .mapToInt(r -> (r.getLastRow() - r.getFirstRow() + 1) * (r.getLastColumn() - r.getFirstColumn() + 1))
                .sum();
            
            if (catPointCount != valPointCount) {
                System.err.println("⚠️ 警告：分类轴数据点数量(" + catPointCount + ")与数值轴数据点数量(" + valPointCount + ")不匹配！");
                System.err.println("   这可能导致图表显示异常。");
            } else {
                System.out.println("✅ 数据点数量验证通过：分类轴和数值轴各有 " + catPointCount + " 个数据点");
            }
            
            setNonContiguousCellReferences(chart, sheet, catRangesForBinding, valRangesForBinding);

            // 10. 导出到文件
            try (FileOutputStream out = new FileOutputStream("带折线图的Excel示例.xlsx")) {
                workbook.write(out);
                System.out.println("✅ Excel 文件已成功生成：带折线图的Excel示例.xlsx");
            }

        } catch (IOException e) {
            e.printStackTrace();
        }
    }

    /**
     * 从多个不连续的单元格范围收集字符串数据
     * 
     * @param sheet 工作表
     * @param ranges 单元格范围列表
     * @return 收集到的字符串数据列表
     */
    private static List<String> collectStringDataFromRanges(XSSFSheet sheet, List<CellRangeAddress> ranges) {
        List<String> dataList = new ArrayList<>();
        for (CellRangeAddress range : ranges) {
            for (int rowIdx = range.getFirstRow(); rowIdx <= range.getLastRow(); rowIdx++) {
                Row row = sheet.getRow(rowIdx);
                if (row != null) {
                    for (int colIdx = range.getFirstColumn(); colIdx <= range.getLastColumn(); colIdx++) {
                        Cell cell = row.getCell(colIdx);
                        if (cell != null) {
                            switch (cell.getCellType()) {
                                case STRING:
                                    dataList.add(cell.getStringCellValue());
                                    break;
                                case NUMERIC:
                                    if (DateUtil.isCellDateFormatted(cell)) {
                                        dataList.add(cell.getDateCellValue().toString());
                                    } else {
                                        dataList.add(String.valueOf(cell.getNumericCellValue()));
                                    }
                                    break;
                                case BOOLEAN:
                                    dataList.add(String.valueOf(cell.getBooleanCellValue()));
                                    break;
                                case FORMULA:
                                    // 对于公式，获取计算结果
                                    try {
                                        if (sheet instanceof XSSFSheet) {
                                            XSSFFormulaEvaluator evaluator = new XSSFFormulaEvaluator((XSSFWorkbook) sheet.getWorkbook());
                                            CellValue cellValue = evaluator.evaluate(cell);
                                            switch (cellValue.getCellType()) {
                                                case STRING:
                                                    dataList.add(cellValue.getStringValue());
                                                    break;
                                                case NUMERIC:
                                                    dataList.add(String.valueOf(cellValue.getNumberValue()));
                                                    break;
                                                case BOOLEAN:
                                                    dataList.add(String.valueOf(cellValue.getBooleanValue()));
                                                    break;
                                                default:
                                                    dataList.add("");
                                                    break;
                                            }
                                        } else {
                                            dataList.add(cell.getCellFormula());
                                        }
                                    } catch (Exception e) {
                                        dataList.add(cell.getCellFormula());
                                    }
                                    break;
                                default:
                                    dataList.add("");
                                    break;
                            }
                        } else {
                            dataList.add("");
                        }
                    }
                }
            }
        }
        return dataList;
    }

    /**
     * 从多个不连续的单元格范围收集数值数据
     * 
     * @param sheet 工作表
     * @param ranges 单元格范围列表
     * @return 收集到的数值数据列表
     */
    private static List<Double> collectNumericDataFromRanges(XSSFSheet sheet, List<CellRangeAddress> ranges) {
        List<Double> dataList = new ArrayList<>();
        for (CellRangeAddress range : ranges) {
            for (int rowIdx = range.getFirstRow(); rowIdx <= range.getLastRow(); rowIdx++) {
                Row row = sheet.getRow(rowIdx);
                if (row != null) {
                    for (int colIdx = range.getFirstColumn(); colIdx <= range.getLastColumn(); colIdx++) {
                        Cell cell = row.getCell(colIdx);
                        if (cell != null) {
                            switch (cell.getCellType()) {
                                case NUMERIC:
                                    dataList.add(cell.getNumericCellValue());
                                    break;
                                case STRING:
                                    try {
                                        dataList.add(Double.parseDouble(cell.getStringCellValue()));
                                    } catch (NumberFormatException e) {
                                        dataList.add(null); // 无法转换的值设为null
                                    }
                                    break;
                                case FORMULA:
                                    try {
                                        dataList.add(cell.getNumericCellValue());
                                    } catch (Exception e) {
                                        dataList.add(null);
                                    }
                                    break;
                                default:
                                    dataList.add(null);
                                    break;
                            }
                        } else {
                            dataList.add(null);
                        }
                    }
                }
            }
        }
        return dataList;
    }

    /**
     * 设置非连续单元格引用以保持数据绑定
     * 此方法通过操作底层 XML 来设置非连续的单元格引用
     * 
     * 调用时机：
     * 1. 推荐在 plot 之后调用（此时图表已完全创建，确保设置生效，不会被 plot 方法覆盖）
     * 2. 也可以在 addSeries 之后、plot 之前调用（此时图表数据结构已创建，可以提前设置）
     * 
     * 注意：
     * - 必须在 addSeries 之后调用，因为此时图表的数据结构（CTLineSer）已经创建
     * - 如果 catRanges 和 valRanges 都为 null 或空，方法会直接返回，不做任何修改
     * - 如果在 plot 之前调用后遇到问题，建议改为在 plot 之后调用
     * 
     * @param chart 图表对象
     * @param sheet 工作表
     * @param catRanges 分类数据的单元格范围列表（如果为null或空，则跳过设置）
     * @param valRanges 数值数据的单元格范围列表（如果为null或空，则跳过设置）
     */
    private static void setNonContiguousCellReferences(XSSFChart chart, XSSFSheet sheet, 
                                                        List<CellRangeAddress> catRanges, 
                                                        List<CellRangeAddress> valRanges) {
        // 如果范围列表为空，直接返回（表示使用默认的连续数据源）
        if ((catRanges == null || catRanges.isEmpty()) && 
            (valRanges == null || valRanges.isEmpty())) {
            return;
        }
        
        try {
            String sheetName = sheet.getSheetName();
            CTPlotArea plotArea = chart.getCTChart().getPlotArea();
            
            // 检查折线图数组是否存在（在 addSeries 之后应该已经创建）
            if (plotArea.getLineChartArray().length > 0) {
                CTLineChart lineChart = plotArea.getLineChartArray(0);
                
                for (int i = 0; i < lineChart.getSerList().size(); i++) {
                    CTLineSer ser = lineChart.getSerArray(i);
                    
                    // 设置分类数据引用（字符串引用）
                    if (catRanges != null && !catRanges.isEmpty()) {
                        // 清除现有的分类数据引用
                        if (ser.isSetCat()) {
                            ser.unsetCat();
                        }
                        
                        // 创建新的分类数据源
                        CTAxDataSource axDataSource = ser.addNewCat();
                        CTStrRef strRef = axDataSource.addNewStrRef();
                        
                        // 构建非连续单元格引用的公式
                        // 格式：'Sheet1'!$A$2:$A$4,'Sheet1'!$C$2:$C$4
                        StringBuilder formula = new StringBuilder();
                        List<String> catDataList = new ArrayList<>();
                        
                        for (int j = 0; j < catRanges.size(); j++) {
                            if (j > 0) {
                                formula.append(",");
                            }
                            CellRangeAddress range = catRanges.get(j);
                            String rangeRef = buildCellRangeReference(sheetName, range);
                            formula.append(rangeRef);
                            
                            // 同时收集数据用于缓存（提高Excel解析的稳定性）
                            for (int rowIdx = range.getFirstRow(); rowIdx <= range.getLastRow(); rowIdx++) {
                                Row row = sheet.getRow(rowIdx);
                                if (row != null) {
                                    for (int colIdx = range.getFirstColumn(); colIdx <= range.getLastColumn(); colIdx++) {
                                        Cell cell = row.getCell(colIdx);
                                        if (cell != null) {
                                            switch (cell.getCellType()) {
                                                case STRING:
                                                    catDataList.add(cell.getStringCellValue());
                                                    break;
                                                case NUMERIC:
                                                    if (DateUtil.isCellDateFormatted(cell)) {
                                                        catDataList.add(cell.getDateCellValue().toString());
                                                    } else {
                                                        catDataList.add(String.valueOf(cell.getNumericCellValue()));
                                                    }
                                                    break;
                                                default:
                                                    catDataList.add("");
                                                    break;
                                            }
                                        } else {
                                            catDataList.add("");
                                        }
                                    }
                                }
                            }
                        }
                        
                        // 设置公式
                        String formulaStr = formula.toString();
                        strRef.setF(formulaStr);
                        
                        // 重要：同时设置缓存数据，提高Excel解析的稳定性和正确性
                        // 这是解决横坐标显示不稳定问题的关键：
                        // 1. 缓存数据确保Excel在打开文件时就能正确显示图表
                        // 2. 即使Excel无法正确解析非连续单元格引用，缓存数据也能保证显示正确
                        // 3. 缓存数据必须与公式中的数据点数量完全匹配
                        if (!catDataList.isEmpty()) {
                            CTStrData strCache = strRef.addNewStrCache();
                            CTUnsignedInt ptCount = strCache.addNewPtCount();
                            ptCount.setVal(catDataList.size());
                            
                            for (int k = 0; k < catDataList.size(); k++) {
                                CTStrVal strVal = strCache.addNewPt();
                                strVal.setIdx(k);
                                String value = catDataList.get(k);
                                // 确保值不为null
                                strVal.setV(value != null ? value : "");
                            }
                            
                            // 调试信息：验证数据点数量
                            System.out.println("分类轴：设置了 " + catDataList.size() + " 个数据点");
                            System.out.println("分类轴公式: " + formulaStr);
                        }
                    }
                    
                    // 设置数值数据引用（数字引用）
                    if (valRanges != null && !valRanges.isEmpty()) {
                        // 清除现有的数值数据引用
                        if (ser.isSetVal()) {
                            ser.unsetVal();
                        }
                        
                        // 创建新的数值数据源
                        CTNumDataSource numDataSource = ser.addNewVal();
                        CTNumRef numRef = numDataSource.addNewNumRef();
                        
                        // 构建非连续单元格引用的公式
                        StringBuilder formula = new StringBuilder();
                        List<Double> valDataList = new ArrayList<>();
                        
                        for (int j = 0; j < valRanges.size(); j++) {
                            if (j > 0) {
                                formula.append(",");
                            }
                            CellRangeAddress range = valRanges.get(j);
                            String rangeRef = buildCellRangeReference(sheetName, range);
                            formula.append(rangeRef);
                            
                            // 同时收集数据用于缓存（提高Excel解析的稳定性）
                            for (int rowIdx = range.getFirstRow(); rowIdx <= range.getLastRow(); rowIdx++) {
                                Row row = sheet.getRow(rowIdx);
                                if (row != null) {
                                    for (int colIdx = range.getFirstColumn(); colIdx <= range.getLastColumn(); colIdx++) {
                                        Cell cell = row.getCell(colIdx);
                                        if (cell != null) {
                                            switch (cell.getCellType()) {
                                                case NUMERIC:
                                                    valDataList.add(cell.getNumericCellValue());
                                                    break;
                                                case STRING:
                                                    try {
                                                        valDataList.add(Double.parseDouble(cell.getStringCellValue()));
                                                    } catch (NumberFormatException e) {
                                                        valDataList.add(null);
                                                    }
                                                    break;
                                                default:
                                                    valDataList.add(null);
                                                    break;
                                            }
                                        } else {
                                            valDataList.add(null);
                                        }
                                    }
                                }
                            }
                        }
                        
                        // 设置公式
                        String formulaStr = formula.toString();
                        numRef.setF(formulaStr);
                        
                        // 重要：同时设置缓存数据，提高Excel解析的稳定性和正确性
                        // 这是解决数值轴显示不稳定问题的关键
                        if (!valDataList.isEmpty()) {
                            CTNumData numCache = numRef.addNewNumCache();
                            CTUnsignedInt ptCount = numCache.addNewPtCount();
                            ptCount.setVal(valDataList.size());
                            
                            for (int k = 0; k < valDataList.size(); k++) {
                                CTNumVal numVal = numCache.addNewPt();
                                numVal.setIdx(k);
                                Double value = valDataList.get(k);
                                if (value != null) {
                                    numVal.setV(value.toString());
                                } else {
                                    // 对于空值，可以设置为空字符串或跳过
                                    // 但Excel通常需要数值，所以这里设置为0或空字符串
                                    numVal.setV("");
                                }
                            }
                            
                            // 调试信息：验证数据点数量
                            System.out.println("数值轴：设置了 " + valDataList.size() + " 个数据点");
                            System.out.println("数值轴公式: " + formulaStr);
                        }
                    }
                }
            }
        } catch (Exception e) {
            System.err.println("❌ 设置非连续单元格引用时出错: " + e.getMessage());
            e.printStackTrace();
            // 不要抛出异常，让程序继续执行，即使设置失败也能生成文件
        }
    }

    /**
     * 构建单元格范围引用字符串
     * 格式：'Sheet1'!$A$2:$A$4 或 Sheet1!$A$2:$A$4（如果工作表名不包含特殊字符）
     * 
     * @param sheetName 工作表名称
     * @param range 单元格范围
     * @return 单元格范围引用字符串
     */
    private static String buildCellRangeReference(String sheetName, CellRangeAddress range) {
        // 如果工作表名包含空格或特殊字符，需要用单引号括起来
        boolean needQuotes = sheetName.contains(" ") || sheetName.contains("-") || 
                            sheetName.contains("'") || sheetName.contains("!");
        
        String sheetRef = needQuotes ? "'" + sheetName.replace("'", "''") + "'" : sheetName;
        
        // 将列索引转换为列字母（A, B, C, ...）
        String startCol = getColumnLetter(range.getFirstColumn());
        String endCol = getColumnLetter(range.getLastColumn());
        
        // Excel 行号从1开始，所以需要加1
        int startRow = range.getFirstRow() + 1;
        int endRow = range.getLastRow() + 1;
        
        // 如果只有一个单元格
        if (range.getFirstRow() == range.getLastRow() && 
            range.getFirstColumn() == range.getLastColumn()) {
            return sheetRef + "!$" + startCol + "$" + startRow;
        }
        
        // 如果是连续范围
        return sheetRef + "!$" + startCol + "$" + startRow + ":$" + endCol + "$" + endRow;
    }

    /**
     * 将列索引转换为列字母（0 -> A, 1 -> B, ..., 25 -> Z, 26 -> AA, ...）
     * 
     * @param columnIndex 列索引（从0开始）
     * @return 列字母
     */
    private static String getColumnLetter(int columnIndex) {
        StringBuilder columnLetter = new StringBuilder();
        columnIndex++; // Excel列从1开始（A=1, B=2, ...）
        
        while (columnIndex > 0) {
            columnIndex--;
            columnLetter.insert(0, (char) ('A' + (columnIndex % 26)));
            columnIndex /= 26;
        }
        
        return columnLetter.toString();
    }
}