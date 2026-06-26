/**
 *
 */
package top.csaf.easypoi.excel.graph.builder;

import top.csaf.easypoi.excel.graph.constant.ExcelGraphElementType;
import top.csaf.easypoi.excel.graph.constant.ExcelGraphType;
import top.csaf.easypoi.excel.graph.entity.ExcelGraph;
import top.csaf.easypoi.excel.graph.entity.ExcelGraphElement;
import top.csaf.easypoi.excel.graph.entity.ExcelTitleCell;
import top.csaf.easypoi.util.PoiCellUtil;
import top.csaf.easypoi.util.PoiExcelGraphDataUtil;
import org.apache.commons.lang3.StringUtils;
import org.apache.poi.ss.usermodel.ClientAnchor;
import org.apache.poi.ss.usermodel.Drawing;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xddf.usermodel.chart.AxisCrosses;
import org.apache.poi.xddf.usermodel.chart.AxisPosition;
import org.apache.poi.xddf.usermodel.chart.ChartTypes;
import org.apache.poi.xddf.usermodel.chart.LegendPosition;
import org.apache.poi.xddf.usermodel.chart.ScatterStyle;
import org.apache.poi.xddf.usermodel.chart.XDDFCategoryAxis;
import org.apache.poi.xddf.usermodel.chart.XDDFChart;
import org.apache.poi.xddf.usermodel.chart.XDDFChartData;
import org.apache.poi.xddf.usermodel.chart.XDDFDataSource;
import org.apache.poi.xddf.usermodel.chart.XDDFDataSourcesFactory;
import org.apache.poi.xddf.usermodel.chart.XDDFNumericalDataSource;
import org.apache.poi.xddf.usermodel.chart.XDDFScatterChartData;
import org.apache.poi.xddf.usermodel.chart.XDDFValueAxis;
import org.apache.poi.xssf.usermodel.XSSFClientAnchor;
import org.apache.poi.xssf.usermodel.XSSFDrawing;
import org.apache.poi.xssf.usermodel.XSSFSheet;

import java.util.ArrayList;
import java.util.List;

/**
 * @author xfworld
 * @version 1.0
 * @since 2015-12-30
 */
public class ExcelChartBuildService {

    /**
     * @param workbook
     * @param graphList
     * @param build     通过实时数据行来重新计算图形定义
     * @param append
     */
    public static void createExcelChart(Workbook workbook, List<ExcelGraph> graphList, Boolean build,
                                        Boolean append) {
        if (workbook != null && graphList != null) {
            //设定默认第一个sheet为数据项
            Sheet dataSouce = workbook.getSheetAt(0);
            if (dataSouce != null) {
                buildTitle(dataSouce, graphList);
                if (build) {
                    PoiExcelGraphDataUtil.buildGraphData(dataSouce, graphList);
                }
                if (append) {
                    buildExcelChart(dataSouce, dataSouce, graphList);
                } else {
                    Sheet sheet = workbook.createSheet("图形界面");
                    buildExcelChart(dataSouce, sheet, graphList);
                }
            }
        }
    }

    /**
     * 构建基础图形
     *
     * @param drawing
     * @param anchor
     * @param dataSourceSheet
     * @param graph
     */
    private static void buildExcelChart(Drawing drawing, ClientAnchor anchor, Sheet dataSourceSheet,
                                        ExcelGraph graph) {
        if (!(drawing instanceof XSSFDrawing) || !(anchor instanceof XSSFClientAnchor)
                || !(dataSourceSheet instanceof XSSFSheet)) {
            return;
        }

        XDDFChart chart = ((XSSFDrawing) drawing).createChart((XSSFClientAnchor) anchor);
        chart.getOrAddLegend().setPosition(LegendPosition.TOP_RIGHT);

        XDDFCategoryAxis bottomAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis leftAxis = chart.createValueAxis(AxisPosition.LEFT);
        leftAxis.setCrosses(AxisCrosses.AUTO_ZERO);

        ExcelGraphElement categoryElement = graph.getCategory();
        XDDFDataSource<?> categoryChart = buildCategoryDataSource((XSSFSheet) dataSourceSheet, categoryElement);
        List<XDDFNumericalDataSource<? extends Number>> chartValueList = buildValueDataSource(
                (XSSFSheet) dataSourceSheet, graph.getValueList());

        if (graph.getGraphType().equals(ExcelGraphType.LINE_CHART)) {
            XDDFChartData data = chart.createData(ChartTypes.LINE, bottomAxis, leftAxis);
            buildChartData(data, categoryChart, chartValueList, graph.getTitle());
            chart.plot(data);
        } else {
            XDDFChartData data = chart.createData(ChartTypes.SCATTER, bottomAxis, leftAxis);
            if (data instanceof XDDFScatterChartData) {
                ((XDDFScatterChartData) data).setStyle(ScatterStyle.LINE_MARKER);
            }
            buildChartData(data, categoryChart, chartValueList, graph.getTitle());
            chart.plot(data);
        }
    }

    /**
     * 构建多个图形对象
     *
     * @param dataSourceSheet
     * @param tragetSheet
     * @param graphList
     */
    private static void buildExcelChart(Sheet dataSourceSheet, Sheet tragetSheet,
                                        List<ExcelGraph> graphList) {
        int len = graphList.size();
        if (len == 1) {
            buildExcelChart(dataSourceSheet, tragetSheet, graphList.get(0));
        } else {
            int drawStart = 0;
            int drawEnd = 20;
            Drawing drawing = PoiExcelGraphDataUtil.getDrawingPatriarch(tragetSheet);
            for (int i = 0; i < len; i++) {
                ExcelGraph graph = graphList.get(i);
                ClientAnchor anchor = drawing.createAnchor(0, 0, 0, 0, 0, drawStart, 15, drawEnd);
                buildExcelChart(drawing, anchor, dataSourceSheet, graph);
                drawStart = drawStart + drawEnd;
                drawEnd = drawEnd + drawEnd;
            }
        }
    }

    /**
     * 构建图形对象
     *
     * @param dataSourceSheet
     * @param tragetSheet
     * @param graph
     */
    private static void buildExcelChart(Sheet dataSourceSheet, Sheet tragetSheet, ExcelGraph graph) {
        Drawing drawing = PoiExcelGraphDataUtil.getDrawingPatriarch(tragetSheet);
        ClientAnchor anchor = drawing.createAnchor(0, 0, 0, 0, 0, 0, 15, 20);
        buildExcelChart(drawing, anchor, dataSourceSheet, graph);
    }

    /**
     * 构建Title
     *
     * @param sheet
     * @param graph
     */
    private static void buildTitle(Sheet sheet, ExcelGraph graph) {
        int cellTitleLen = graph.getTitleCell().size();
        int titleLen = graph.getTitle().size();
        if (titleLen > 0) {
            return;
        }
        for (int i = 0; i < cellTitleLen; i++) {
            ExcelTitleCell titleCell = graph.getTitleCell().get(i);
            if (titleCell != null) {
                graph.getTitle().add(PoiCellUtil.getCellValue(sheet, titleCell.getRow(), titleCell.getCol()));
            }
        }
    }

    /**
     * 构建Title
     *
     * @param sheet
     * @param graphList
     */
    private static void buildTitle(Sheet sheet, List<ExcelGraph> graphList) {
        if (graphList != null && graphList.size() > 0) {
            for (ExcelGraph graph : graphList) {
                if (graph != null) {
                    buildTitle(sheet, graph);
                }
            }
        }
    }

    /**
     * @param data
     * @param categoryChart
     * @param chartValueList
     * @param title
     */
    private static void buildChartData(XDDFChartData data, XDDFDataSource<?> categoryChart,
                                       List<XDDFNumericalDataSource<? extends Number>> chartValueList,
                                       List<String> title) {
        int i = 0;
        for (XDDFNumericalDataSource<? extends Number> source : chartValueList) {
            XDDFChartData.Series series = data.addSeries(categoryChart, source);
            if (i < title.size() && StringUtils.isNotBlank(title.get(i))) {
                series.setTitle(title.get(i), null);
            }
            i++;
        }
    }

    /**
     * 构建数据源
     *
     * @param dataSourceSheet
     * @param graphElementList
     * @return
     */
    private static List<XDDFNumericalDataSource<? extends Number>> buildValueDataSource(
            XSSFSheet dataSourceSheet, List<ExcelGraphElement> graphElementList) {
        List<XDDFNumericalDataSource<? extends Number>> dataSourceList = new ArrayList<XDDFNumericalDataSource<? extends Number>>();
        if (graphElementList != null && graphElementList.size() > 0) {
            for (ExcelGraphElement ele : graphElementList) {
                dataSourceList.add(XDDFDataSourcesFactory.fromNumericCellRange(dataSourceSheet,
                        buildCategoryRangeAddress(ele)));
            }
        }
        return dataSourceList;
    }

    private static XDDFDataSource<?> buildCategoryDataSource(XSSFSheet dataSourceSheet,
                                                            ExcelGraphElement categoryElement) {
        if (categoryElement != null
                && categoryElement.getElementType().equals(ExcelGraphElementType.STRING_TYPE)) {
            return XDDFDataSourcesFactory.fromStringCellRange(dataSourceSheet,
                    buildCategoryRangeAddress(categoryElement));
        }
        return XDDFDataSourcesFactory.fromNumericCellRange(dataSourceSheet,
                buildCategoryRangeAddress(categoryElement));
    }

    private static CellRangeAddress buildCategoryRangeAddress(ExcelGraphElement graphElement) {
        return new CellRangeAddress(graphElement.getStartRowNum(), graphElement.getEndRowNum(),
                graphElement.getStartColNum(), graphElement.getEndColNum());
    }
}
