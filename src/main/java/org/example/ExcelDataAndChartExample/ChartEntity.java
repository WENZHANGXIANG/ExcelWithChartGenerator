package org.example.ExcelDataAndChartExample;

import lombok.Getter;
import lombok.Setter;
import org.apache.poi.xddf.usermodel.chart.ChartTypes;

/**
 * @program: service-dashboard-data
 * @ClassName ChartEntity
 * @description: 图表实体
 * @author: xiongsg
 * @create: 2024-09-29 14:50
 * @Version 1.0
 **/
@Setter
@Getter

public class ChartEntity {
    /**
     * 图表类型
     *
     */
    private ChartTypes chartType;
    /**
     * 图表的左上角坐标列
     */
    private int col1 = 0;
    /**
     * 图表的左上角坐标行
     */
    private int row1 = 0;
    /**
     * 图表的右下角坐标列
     */
    private int col2 = 0;
    /**
     * 图表的右下角坐标行t
     */
    private int row2 = 0;

    /**
     * 标题名称
     */
    private String titleName;
    /**
     * x轴名称
     */
    private String xAxisName;
    /**
     * y轴名称
     */
    private String yAxisName;

    public ChartEntity() {
    }

    public ChartEntity(int col1, int row1, int col2, int row2){
        this.col1 = col1;
        this.row1 = row1;
        this.col2 = col2;
        this.row2 = row2;
    }
    public ChartEntity(ChartTypes chartType, int col1, int row1, int col2, int row2, String titleName, String xAxisName, String yAxisName) {
        this.chartType = chartType;
        this.col1 = col1;
        this.row1 = row1;
        this.col2 = col2;
        this.row2 = row2;
        this.titleName = titleName;
        this.xAxisName = xAxisName;
        this.yAxisName = yAxisName;
    }

}
