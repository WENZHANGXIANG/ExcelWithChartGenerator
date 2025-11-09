package org.example.ExcelDataAndChartExample;

import com.alibaba.fastjson.JSON;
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
import java.util.List;

/**
 * {@code @description:表格添加散点图表}
 * {@code @author:} xiongsg
 * {@code @create:} 2024/11/21 14:59
 * {@code @Version} 1.0
 **/
public class ScatterChartExample {
    public static void main(String[] args) {
        XSSFWorkbook workbook = new XSSFWorkbook();
        // 创建工作表
        XSSFSheet sheet = workbook.createSheet("散点图");
        List<List<Double>> sheetDataList = new ArrayList<>();
        List<Double> list = Arrays.asList(1.5, 4.0, 7.0, 9.0);
        List<Double> list2 = Arrays.asList(11.5, 4.0, 6.0, 4.0);
        sheetDataList.add(list);
        sheetDataList.add(list2);
        List<Object> heads = Arrays.asList("A", "B", "C", "D");
        ChartEntity chartEntity = new ChartEntity(ChartTypes.LINE, 0, 0, 8, 30, "散点图", "X轴", "Y轴");
        //表格添加散点图表
        createScatterChart(sheet, sheetDataList, heads, chartEntity);
        // 保存工作簿
        try (FileOutputStream fileOut = new FileOutputStream("ScatterChartExample.xlsx")) {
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
    public static void createScatterChart(XSSFSheet sheet, List<List<Double>> sheetDataList, List<Object> heads, ChartEntity chartEntity) {

        int row1 = chartEntity.getRow1();
        int row2 = chartEntity.getRow2();
        int col1 = chartEntity.getCol1();
        int col2 = chartEntity.getCol2();
        // 设置图表列宽
        for (int i = col1; i < col2; i++) {
            sheet.setColumnWidth(i, 6000);
        }

        // 创建工作簿和工作表
        Double[] data1 = new ArrayList<>(sheetDataList.get(0)).toArray(new Double[]{});
        Double[] data2 = new ArrayList<>(sheetDataList.get(1)).toArray(new Double[]{});
        // 创建图表
        XSSFDrawing drawing = sheet.createDrawingPatriarch();
        ClientAnchor anchor = drawing.createAnchor(0, 0, 0, 0, col1, row1, col2, row2);

        XSSFChart chart = drawing.createChart(anchor);
        chart.setTitleText("散点图示例");
        chart.setTitleOverlay(false);

        // 设置 X 轴和 Y 轴
        XDDFValueAxis bottomAxis = chart.createValueAxis(AxisPosition.BOTTOM);
        XDDFValueAxis leftAxis = chart.createValueAxis(AxisPosition.LEFT);
        bottomAxis.setCrosses(AxisCrosses.AUTO_ZERO);
        leftAxis.setCrosses(AxisCrosses.AUTO_ZERO);
//        XDDFValueAxis bottomAxis = chart.createValueAxis(AxisPosition.BOTTOM);
//        bottomAxis.setTitle("前台解决率（%）");
//        bottomAxis.setCrosses(AxisCrosses.MIN);
//        // 设置 Y 轴方向为逆
//        bottomAxis.setOrientation(AxisOrientation.MAX_MIN);
//        //值(Y轴)轴,标题位置
//        XDDFValueAxis leftAxis = chart.createValueAxis(AxisPosition.LEFT);
//        leftAxis.setTitle("自助解决率（%）");
//        // 设置 X 轴方向为顺
//        leftAxis.setCrosses(AxisCrosses.MAX);
//        leftAxis.setOrientation(AxisOrientation.MIN_MAX);
        XDDFScatterChartData data = null;
        int count = 72; // 循环计数器
        for (int i = 0; i < data1.length; i++) {
            List<Double> datas1 = JSON.parseArray(JSON.toJSONString(data1[i]), Double.class);
            List<Double> datas2 = JSON.parseArray(JSON.toJSONString(data2[i]), Double.class);
            // 创建数据系列
            XDDFNumericalDataSource<Double> bottomDataSource = XDDFDataSourcesFactory.fromArray(datas1.toArray(new Double[]{}));
            XDDFNumericalDataSource<Double> leftDataSource = XDDFDataSourcesFactory.fromArray(datas2.toArray(new Double[]{}));

            // 生成数据
            if (data == null) {
                data = (XDDFScatterChartData) chart.createData(ChartTypes.SCATTER, bottomAxis, leftAxis);
                // 是否自动生成颜色
                data.setVaryColors(false);
            }
            XDDFScatterChartData.Series series = (XDDFScatterChartData.Series) data.addSeries(bottomDataSource, leftDataSource);
            series.setTitle("标题：李四\n示例：尼1", null);
            // 设置散点图的样式
            series.setSmooth(false); // 不使用平滑曲线
            series.setMarkerStyle(MarkerStyle.CIRCLE); // 设置标记样式为圆形
            if (count >= 12) {
                // 计数器减一
                count = count - 5;
            }
            series.setMarkerSize((short) count);//最小2，最大72
            // 去除连接线
            chart.getCTChart().getPlotArea().getScatterChartArray(0).getSerArray(i).addNewSpPr().addNewLn().addNewNoFill();
        }

        chart.plot(data);
    }
}

