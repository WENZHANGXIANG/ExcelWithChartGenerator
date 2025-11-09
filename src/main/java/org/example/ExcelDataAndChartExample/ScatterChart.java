package org.example.ExcelDataAndChartExample;

import org.apache.commons.lang3.StringUtils;
import org.apache.poi.ss.usermodel.ClientAnchor;
import org.apache.poi.xddf.usermodel.XDDFLineProperties;
import org.apache.poi.xddf.usermodel.XDDFNoFillProperties;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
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
 * @description:表格添加散点图表
 * @author: xiongsg
 * @create: 2024/11/21 14:59
 * @Version 1.0
 **/
public class ScatterChart {
    public static void main(String[] args) {
        XSSFWorkbook workbook = new XSSFWorkbook();
        // 创建工作表
        XSSFSheet sheet = workbook.createSheet("散点图");
        List<List<Double>> sheetDataList = new ArrayList<>();
        List<Double> list = Arrays.asList(1.5, 4.0, 7.0, 9.0);
        List<Double> list2 = Arrays.asList(11.5, 4.0, 6.0, 4.0);
        sheetDataList.add(list);
        sheetDataList.add(list2);
        List<String> titles = Arrays.asList("A", "B");
        List<String> heads = Arrays.asList("A", "B", "C", "D");
        ChartEntity chartEntity = new ChartEntity(ChartTypes.SCATTER, 0, 0, 8, 30, "散点图", "X轴", "Y轴");
        //表格添加散点图表
        createScatterChart(sheet, sheetDataList, titles, heads, chartEntity);
        // 保存工作簿
        try (FileOutputStream fileOut = new FileOutputStream("ScatterChart.xlsx")) {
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
     * 表格添加散点图表
     *
     * @param sheet
     * @param sheetDataList
     * @param heads
     */
    public static void createScatterChart(XSSFSheet sheet, List<List<Double>> sheetDataList, List<String> titles, List<String> heads, ChartEntity chartEntity) {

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

        // 创建图表
        XSSFDrawing drawing = sheet.createDrawingPatriarch();
        ClientAnchor anchor = drawing.createAnchor(0, 0, 0, 0, col1, row1, col2, row2);

        XSSFChart chart = drawing.createChart(anchor);
        chart.setTitleText("散点图示例");
        //标题是否覆盖图表
        chart.setTitleOverlay(false);
        //设置图表标题
        chart.setTitleText(chartEntity.getTitleName());

        // 设置 X 轴和 Y 轴
        // 横轴位置
        XDDFCategoryAxis xAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        // 纵轴位置
        XDDFValueAxis yAxis = chart.createValueAxis(AxisPosition.LEFT);
        // 坐标轴名称
        xAxis.setTitle(chartEntity.getXAxisName());
        yAxis.setTitle(chartEntity.getYAxisName());
        // 坐标轴交叉点
        xAxis.setCrosses(AxisCrosses.AUTO_ZERO);
        yAxis.setCrosses(AxisCrosses.AUTO_ZERO);

        // 坐标轴数值方向
        // xAxis.setOrientation(AxisOrientation.MAX_MIN);
        // yAxis.setOrientation(AxisOrientation.MIN_MAX);
        XDDFScatterChartData data = (XDDFScatterChartData) chart.createData(ChartTypes.SCATTER, xAxis, yAxis);
        // 是否自动生成颜色
        data.setVaryColors(false);

        //动态数据
        //x轴数据
        XDDFDataSource<String> xData = XDDFDataSourcesFactory.fromArray(headArray);
        int count = 72; // 循环计数器
        for (int i = 0; i < sheetDataList.size(); i++) {
            List<Double> sheetData = sheetDataList.get(i);
            String title = titles.get(i);
            Double[] yArray = sheetData.stream().map(e -> StringUtils.isBlank(String.valueOf(e)) ? null : e).toArray(Double[]::new);
            //y轴数据
            XDDFNumericalDataSource<Double> yData = XDDFDataSourcesFactory.fromArray(yArray);
            XDDFScatterChartData.Series series = (XDDFScatterChartData.Series) data.addSeries(xData, yData);
            // 图例标题
            series.setTitle(title, null);
            // 设置散点图的样式
            series.setSmooth(false); // 不使用平滑曲线
            series.setMarkerStyle(MarkerStyle.CIRCLE); // 设置标记样式为圆形

            series.setMarkerSize((short) Math.max(count - 5 * yArray.length, 12));//最小12，最大72
            // 去除连接线
//            for (int j = 0; j < yArray.length; j++) {
//                chart.getCTChart().getPlotArea().getScatterChartArray(0).getSerArray(j).addNewSpPr().addNewLn().addNewNoFill();
//            }
            // 去除连接线的简单方法
            if (series.getShapeProperties() == null) {
                series.setShapeProperties(new XDDFShapeProperties());
            }
            XDDFLineProperties line = new XDDFLineProperties();
            line.setFillProperties(new XDDFNoFillProperties());
            series.getShapeProperties().setLineProperties(line);

        }

        // 重要：手动设置分类轴的刻度标签
        try {
            CTPlotArea plotArea = chart.getCTChart().getPlotArea();
            if (plotArea.getCatAxArray().length > 0) {
                CTCatAx catAx = plotArea.getCatAxArray(0);

                // 清除自动生成的刻度标签
                if (catAx.isSetAuto()) {
                    catAx.getAuto().setVal(false);
                }

                // 设置分类轴的刻度间隔
                if (!catAx.isSetTickLblSkip()) {
                    catAx.addNewTickLblSkip().setVal(1);
                }

                // 确保显示所有分类标签
                if (!catAx.isSetNoMultiLvlLbl()) {
                    catAx.addNewNoMultiLvlLbl().setVal(false);
                }
            }
        } catch (Exception e) {
            e.printStackTrace();
        }

        // 在chart.plot(data);之前添加以下代码
        try {
            CTPlotArea plotArea = chart.getCTChart().getPlotArea();
            if (plotArea.getScatterChartArray().length > 0) {
                CTScatterChart scatterChart = plotArea.getScatterChartArray(0);

                for (int i = 0; i < scatterChart.sizeOfSerArray(); i++) {
                    CTScatterSer ser = scatterChart.getSerArray(i);

                    // 清除现有的分类数据引用
                    if (ser.isSetXVal()) {
                        ser.unsetXVal();
                    }

                    // 添加字符串引用
                    CTAxDataSource axDataSource = ser.addNewXVal();
                    CTStrRef strRef = axDataSource.addNewStrRef();

                    // 创建分类标签的引用
                    StringBuilder formula = new StringBuilder("\"");
                    for (int j = 0; j < heads.size(); j++) {
                        if (j > 0) formula.append(",");
                        formula.append(heads.get(j));
                    }
                    formula.append("\"");

                    strRef.setF(formula.toString());
                }
            }
        } catch (Exception e) {
            e.printStackTrace();
        }


        chart.plot(data);
    }
}

