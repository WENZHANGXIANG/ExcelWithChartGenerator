package org.example.ExcelDataAndChartExample;

import org.apache.commons.lang3.StringUtils;
import org.apache.poi.ss.usermodel.ClientAnchor;
import org.apache.poi.xddf.usermodel.*;
import org.apache.poi.xddf.usermodel.chart.*;
import org.apache.poi.xssf.usermodel.XSSFChart;
import org.apache.poi.xssf.usermodel.XSSFDrawing;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTBarSer;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTBoolean;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDLbls;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPlotArea;

import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;

/**
 * @description:表格添加柱形图表
 * @author: xiongsg
 * @create: 2024/11/21 14:48
 * @Version 1.0
 **/
public class BarChart {
    public static void main(String[] args) {
        XSSFWorkbook workbook = new XSSFWorkbook();
        // 创建工作表
        XSSFSheet sheet = workbook.createSheet("柱形图");
        List<List<Double>> sheetDataList = new ArrayList<>();
        List<Double> list = Arrays.asList(1.5, 4.0, 7.0, 9.0);
        List<Double> list2 = Arrays.asList(11.5, 4.0, 6.0, 4.0);
        sheetDataList.add(list);
        sheetDataList.add(list2);
        List<String> titles = Arrays.asList("A", "B");
        List<String> heads = Arrays.asList("A", "B", "C", "D");
        ChartEntity chartEntity = new ChartEntity(ChartTypes.BAR, 0, 0, 8, 30, "柱形图", "X轴", "Y轴");
        //表格添加柱形图表
        createBarChart(sheet, sheetDataList, titles, heads, chartEntity);
        // 保存工作簿
        try (FileOutputStream fileOut = new FileOutputStream("BarChart.xlsx")) {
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
     * 表格添加柱形图表
     *
     * @param sheet
     * @param sheetDataList
     * @param heads
     */
    public static void createBarChart(XSSFSheet sheet, List<List<Double>> sheetDataList, List<String> titles, List<String> heads, ChartEntity chartEntity) {

        int row1 = chartEntity.getRow1();
        int row2 = chartEntity.getRow2();
        int col1 = chartEntity.getCol1();
        int col2 = chartEntity.getCol2();
        // 设置图表列宽
        for (int i = col1; i < col2; i++) {
            sheet.setColumnWidth(i, 6000);
        }
        //y轴显示数据
        String[] headArray = heads.toArray(new String[]{});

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
        // 横轴位置
        XDDFCategoryAxis xAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        // 纵轴位置
        XDDFValueAxis yAxis = chart.createValueAxis(AxisPosition.LEFT);
        // 坐标轴名称
        xAxis.setTitle(chartEntity.getXAxisName());
        yAxis.setTitle(chartEntity.getYAxisName());
        //设置柱表两端的柱子 不要被遮挡
        yAxis.setCrossBetween(AxisCrossBetween.BETWEEN);

        //动态数据
        //x轴数据
        XDDFDataSource<String> xData = XDDFDataSourcesFactory.fromArray(headArray);
        //柱状图数据
        XDDFBarChartData data = (XDDFBarChartData) chart.createData(chartEntity.getChartType(), xAxis, yAxis);
        // 柱状图垂直
        data.setBarDirection(BarDirection.COL);
        // 不同数据点颜色不同
        data.setVaryColors(true);
        for (int i = 0; i < sheetDataList.size(); i++) {
            List<Double> sheetData = sheetDataList.get(i);
            String title = titles.get(i);
            Double[] yArray = sheetData.stream().map(e -> StringUtils.isBlank(String.valueOf(e)) ? null : e).toArray(Double[]::new);
            //y轴数据
            XDDFNumericalDataSource<Double> yData = XDDFDataSourcesFactory.fromArray(yArray);
            XDDFChartData.Series series = data.addSeries(xData, yData);
            series.setTitle(title, null);
            // 数据标签引导线显示
            series.setShowLeaderLines(false);
            XDDFShapeProperties shapeProperties = series.getShapeProperties();
            if (shapeProperties == null) {
                shapeProperties = new XDDFShapeProperties();
                series.setShapeProperties(shapeProperties);
            }
            XDDFLineProperties lineProperties = shapeProperties.getLineProperties();
            if (lineProperties == null) {
                lineProperties = new XDDFLineProperties();
                shapeProperties.setLineProperties(lineProperties);
                series.setLineProperties(lineProperties);
            }
            lineProperties.setWidth(2.5);
            // 设置线条端点样式
            lineProperties.setLineCap(LineCap.FLAT);
        }
        //设置数字标签 但是会显示所有的数据如x周的数据  所以要取消掉其他的
        CTPlotArea plotArea = chart.getCTChart().getPlotArea();
        for (CTBarSer ser : plotArea.getBarChartArray(0).getSerList()) {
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
        chart.plot(data);
    }
}

