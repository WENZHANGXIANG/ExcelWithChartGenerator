package org.example.ExcelDataAndChartExample;

import org.apache.commons.lang3.StringUtils;
import org.apache.poi.ss.usermodel.ClientAnchor;
import org.apache.poi.xddf.usermodel.*;
import org.apache.poi.xddf.usermodel.chart.*;
import org.apache.poi.xssf.usermodel.XSSFChart;
import org.apache.poi.xssf.usermodel.XSSFDrawing;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openxmlformats.schemas.drawingml.x2006.chart.*;

import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;

/**
 * @description:导出折线图到excel
 * @author: xiongsg
 * @create: 2024/11/21 14:26
 * @Version 1.0
 **/
public class LineChart {
    public static void main(String[] args) {
        XSSFWorkbook workbook = new XSSFWorkbook();
        // 创建工作表
        XSSFSheet sheet = workbook.createSheet("折线图");
        List<List<Double>> sheetDataList = new ArrayList<>();
        List<Double> list = Arrays.asList(1.5, 4.0, 7.0, 9.0);
        List<Double> list2 = Arrays.asList(11.5, 4.0, 6.0, 4.0);
        sheetDataList.add(list);
        sheetDataList.add(list2);
        List<String> titles = Arrays.asList("虚线-A", "B");
        List<String> heads = Arrays.asList("A", "B", "C", "D");
        ChartEntity chartEntity = new ChartEntity(ChartTypes.LINE, 0, 0, 8, 30, "折线图", "X轴", "Y轴");
        //表格添加折线图表
        createLineChart(sheet, sheetDataList, titles, heads, chartEntity);
        // 保存工作簿
        try (FileOutputStream fileOut = new FileOutputStream("LineChart.xlsx")) {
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
     * 表格添加折线图表
     *
     * @param sheet
     * @param sheetDataList
     * @param heads
     */
    public static void createLineChart(XSSFSheet sheet, List<List<Double>> sheetDataList, List<String> titles, List<String> heads, ChartEntity chartEntity) {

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

        //动态数据
        //x轴数据
        XDDFDataSource<String> xData = XDDFDataSourcesFactory.fromArray(headArray);
        //折线数据
        XDDFLineChartData data = (XDDFLineChartData) chart.createData(chartEntity.getChartType(), xAxis, yAxis);
        // 不同数据点颜色不同
        data.setVaryColors(false);
        for (int i = 0; i < sheetDataList.size(); i++) {
            List<Double> sheetData = sheetDataList.get(i);
            String title = titles.get(i);
            Double[] yArray = sheetData.stream().map(e -> StringUtils.isBlank(String.valueOf(e)) ? null : e).toArray(Double[]::new);
            //y轴数据
            XDDFNumericalDataSource<Double> yData = XDDFDataSourcesFactory.fromArray(yArray);
            XDDFLineChartData.Series series = (XDDFLineChartData.Series) data.addSeries(xData, yData);
            // 图例标题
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
        }
        //设置数字标签 但是会显示所有的数据如x周的数据  所以要取消掉其他的
        CTPlotArea plotArea = chart.getCTChart().getPlotArea();
        for (CTLineSer ser : plotArea.getLineChartArray(0).getSerList()) {
            CTBoolean ctBoolean = CTBoolean.Factory.newInstance();
            //取消显示标签
            ctBoolean.setVal(false);
            CTDLbls ctdLbls = ser.addNewDLbls();
            //取消显示数据值
            ctdLbls.addNewShowVal().setVal(false);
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
        chart.plot(data);
    }
}

