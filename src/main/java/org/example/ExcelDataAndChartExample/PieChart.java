package org.example.ExcelDataAndChartExample;

import org.apache.commons.lang3.StringUtils;
import org.apache.poi.ss.usermodel.ClientAnchor;
import org.apache.poi.xddf.usermodel.chart.*;
import org.apache.poi.xssf.usermodel.XSSFChart;
import org.apache.poi.xssf.usermodel.XSSFDrawing;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.List;

/**
 * @description:表格添加饼图图表
 * @author: xiongsg
 * @create: 2024/11/21 14:59
 * @Version 1.0
 **/
public class PieChart {

    public static void main(String[] args) {
        XSSFWorkbook workbook = new XSSFWorkbook();
        // 创建工作表
        XSSFSheet sheet = workbook.createSheet("饼图");
        List<List<Double>> sheetDataList = new ArrayList<>();
        List<Double> list = Arrays.asList(1.5, 4.0, 7.0, 9.0);
        sheetDataList.add(list);
        List<String> titles = Collections.singletonList("title");
        List<String> heads = Arrays.asList("A", "B", "C", "D");
        ChartEntity chartEntity = new ChartEntity(ChartTypes.PIE, 0, 0, 8, 30, "饼图", "X轴", "Y轴");
        //表格添加饼图表
        createPieChart(sheet, sheetDataList, titles, heads, chartEntity);
        // 保存工作簿
        try (FileOutputStream fileOut = new FileOutputStream("PieChart.xlsx")) {
            workbook.write(fileOut);
        } catch (IOException e) {
            e.printStackTrace();
        }

        // 关闭工作簿
        try {
            workbook.close();
        } catch (IOException e) {
            e.printStackTrace();
        }
    }

    /**
     * 表格添加饼图表
     *
     * @param sheet
     * @param sheetDataList
     * @param heads
     */
    public static void createPieChart(XSSFSheet sheet, List<List<Double>> sheetDataList, List<String> titles, List<String> heads, ChartEntity chartEntity) {

        int row1 = chartEntity.getRow1();
        int row2 = chartEntity.getRow2();
        int col1 = chartEntity.getCol1();
        int col2 = chartEntity.getCol2();
        // 设置图表列宽
        for (int i = col1; i < col2; i++) {
            sheet.setColumnWidth(i, 6000);
        }
        //y轴显示数据
        String[] headArray = new ArrayList<>(heads).toArray(new String[]{});

        // Create a chart
        XSSFDrawing drawing = sheet.createDrawingPatriarch();
        ClientAnchor anchor = drawing.createAnchor(0, 0, 0, 0, col1, row1, col2, row2);
        XSSFChart chart = drawing.createChart(anchor);
        //标题是否覆盖图表
        chart.setTitleOverlay(false);
        //设置图表标题
        chart.setTitleText(chartEntity.getTitleName());
        // 创建图表系列
        XDDFChartLegend legend = chart.getOrAddLegend();
        // 图标位置
        legend.setPosition(LegendPosition.TOP);

        //动态数据
        //x轴数据
        XDDFDataSource<String> xData = XDDFDataSourcesFactory.fromArray(headArray);
        //饼图数据
        XDDFPieChartData data = (XDDFPieChartData) chart.createData(chartEntity.getChartType(), null, null);
        data.setVaryColors(true);

        List<Double> sheetData = sheetDataList.get(0);
        String title = titles.get(0);
        Double[] yArray = sheetData.stream().map(e -> StringUtils.isBlank(String.valueOf(e)) ? null : e).toArray(Double[]::new);
        //y轴数据
        XDDFNumericalDataSource<Double> yData = XDDFDataSourcesFactory.fromArray(yArray);
        XDDFChartData.Series series = data.addSeries(xData, yData);
        series.setTitle(title, null);
        // 数据标签引导线显示
        series.setShowLeaderLines(true);

        chart.plot(data);
    }
}

