package top.csaf.easypoi.csv.imports;

import top.csaf.easypoi.csv.entity.CsvImportParams;
import top.csaf.easypoi.excel.annotation.ExcelTarget;
import top.csaf.easypoi.excel.entity.ImportParams;
import top.csaf.easypoi.excel.entity.params.ExcelCollectionParams;
import top.csaf.easypoi.excel.entity.params.ExcelImportEntity;
import top.csaf.easypoi.excel.entity.result.ExcelVerifyHandlerResult;
import top.csaf.easypoi.excel.imports.CellValueService;
import top.csaf.easypoi.excel.imports.base.ImportBaseService;
import top.csaf.easypoi.exception.excel.ExcelImportException;
import top.csaf.easypoi.exception.excel.enums.ExcelImportEnum;
import top.csaf.easypoi.handler.inter.IExcelModel;
import top.csaf.easypoi.handler.inter.IReadHandler;
import top.csaf.easypoi.util.PoiPublicUtil;
import top.csaf.easypoi.util.PoiReflectorUtil;
import top.csaf.easypoi.util.PoiValidationUtil;
import top.csaf.easypoi.util.UnicodeInputStream;
import org.apache.commons.lang3.StringUtils;
import org.apache.commons.lang3.builder.ReflectionToStringBuilder;
import org.apache.poi.ss.usermodel.Cell;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.io.*;
import java.lang.reflect.Field;
import java.util.*;

/**
 * Csv 导入服务
 *
 * @author by jueyue on 18-10-3.
 */
public class CsvImportService extends ImportBaseService {

    private final static Logger LOGGER = LoggerFactory.getLogger(CsvImportService.class);

    private CellValueService cellValueServer;

    private boolean verifyFail = false;

    public CsvImportService() {
        this.cellValueServer = new CellValueService();
    }

    public <T> List<T> readExcel(InputStream inputstream, Class<?> pojoClass, CsvImportParams params, IReadHandler readHandler) {
        List collection = new ArrayList();
        try {
            Map<String, ExcelImportEntity> excelParams = new HashMap<String, ExcelImportEntity>();
            List<ExcelCollectionParams> excelCollection = new ArrayList<ExcelCollectionParams>();
            String targetId = null;
            i18nHandler = params.getI18nHandler();
            if (!Map.class.equals(pojoClass)) {
                Field[] fileds = PoiPublicUtil.getClassFields(pojoClass);
                ExcelTarget etarget = pojoClass.getAnnotation(ExcelTarget.class);
                if (etarget != null) {
                    targetId = etarget.value();
                }
                getAllExcelField(targetId, fileds, excelParams, excelCollection, pojoClass, null, null);
            }

            inputstream = new PushbackInputStream(inputstream, 3);
            byte[] head = new byte[3];
            int headLength = inputstream.read(head);
            // 判断 UTF8 是不是有 BOM
            if (headLength == 3 && head[0] == -17 && head[1] == -69 && head[2] == -65) {
                inputstream = new UnicodeInputStream(inputstream);
            } else if (headLength > 0) {
                ((PushbackInputStream) inputstream).unread(head, 0, headLength);
            }
            BufferedReader rows = new BufferedReader(new InputStreamReader(inputstream, params.getEncoding()));
            CsvRowReader csvRows = new CsvRowReader(rows, params);
            for (int j = 0; j < params.getTitleRows(); j++) {
                csvRows.readRow();
            }
            Map<Integer, String> titlemap = getTitleMap(csvRows, params, excelCollection, excelParams);
            // csv文件模板合规性检查
            checkIsValidTemplate(titlemap, excelParams, params, excelCollection);
            int readRow = 0;
            //跳过无效行
            for (int i = 0; i < params.getStartRows(); i++) {
                csvRows.readRow();
            }
            //判断index 和集合,集合情况默认为第一列
            if (excelCollection.size() > 0 && params.getKeyIndex() == null) {
                params.setKeyIndex(0);
            }
            StringBuilder errorMsg;
            String row = null;
            Object object = null;
            List<String> cells;
            while ((cells = csvRows.readRow()) != null) {
                if (cells.isEmpty()) {
                    continue;
                }
                errorMsg = new StringBuilder();
                // 判断是集合元素还是不是集合元素,如果是就继续加入这个集合,不是就创建新的对象
                // keyIndex 如果为空就不处理,仍然处理这一行
                if (params.getKeyIndex() != null && (params.getKeyIndex() >= cells.size() || cells.get(params.getKeyIndex()) == null || StringUtils.isEmpty(cells.get(params.getKeyIndex()))) && object != null) {
                    for (ExcelCollectionParams param : excelCollection) {
                        addListContinue(object, param, cells, titlemap, targetId, params, errorMsg);
                    }
                } else {
                    object = PoiPublicUtil.createObject(pojoClass, targetId);
                    try {
                        Set<Integer> keys = titlemap.keySet();
                        for (Integer cn : keys) {
                            String titleString = (String) titlemap.get(cn);
                            if (excelParams.containsKey(titleString) || Map.class.equals(pojoClass)) {
                                try {
                                    saveFieldValue(params, object, cn < cells.size() ? cells.get(cn) : "", excelParams, titleString);
                                } catch (ExcelImportException e) {
                                    // 如果需要去校验就忽略,这个错误,继续执行
                                    if (params.isNeedVerify() && ExcelImportEnum.GET_VALUE_ERROR.equals(e.getType())) {
                                        errorMsg.append(" ").append(titleString).append(ExcelImportEnum.GET_VALUE_ERROR.getMsg());
                                    }
                                }
                            }
                        }
                        for (ExcelCollectionParams param : excelCollection) {
                            addListContinue(object, param, cells, titlemap, targetId, params, errorMsg);
                        }
                        if (verifyingDataValidity(object, params, pojoClass, errorMsg)) {
                            if (readHandler != null) {
                                readHandler.handler(object);
                            } else {
                                collection.add(object);
                            }
                        }
                    } catch (ExcelImportException e) {
                        LOGGER.error("excel import error , row num:{},obj:{}", readRow, ReflectionToStringBuilder.toString(object));
                        if (!e.getType().equals(ExcelImportEnum.VERIFY_ERROR)) {
                            throw new ExcelImportException(e.getType(), e);
                        }
                    } catch (Exception e) {
                        LOGGER.error("excel import error , row num:{},obj:{}", readRow, ReflectionToStringBuilder.toString(object));
                        throw new RuntimeException(e);
                    }
                }
                readRow++;
            }
            if (readHandler != null) {
                readHandler.doAfterAll();
            }
        } catch (ExcelImportException e) {
            throw e;
        } catch (Exception e) {
            LOGGER.error(e.getMessage(), e);
            throw new ExcelImportException(ExcelImportEnum.GET_VALUE_ERROR, e);
        }
        return collection;
    }


    /**
     * 检查csv模板是否有效
     *
     * @param titlemap        文件标题Map
     * @param excelParams     excel 导入工具类
     * @param params          CSV 导入参数
     * @param excelCollection Excel 对于的 Collection集合
     * @throw ExcelImportException
     */
    private void checkIsValidTemplate(Map<Integer, String> titlemap, Map<String, ExcelImportEntity> excelParams, CsvImportParams params, List<ExcelCollectionParams> excelCollection) {

        if (params.getImportFields() != null) {
            // 同时校验列顺序
            if (params.isNeedCheckOrder()) {

                if (params.getImportFields().length != titlemap.size()) {
                    LOGGER.error("CSV 列顺序不一致");
                    throw new ExcelImportException(ExcelImportEnum.IS_NOT_A_VALID_CSV_TEMPLATE);
                }
                int i = 0;
                for (String title : titlemap.values()) {
                    if (!StringUtils.equals(title, params.getImportFields()[i++])) {
                        LOGGER.error("CSV 列顺序不一致");
                        throw new ExcelImportException(ExcelImportEnum.IS_NOT_A_VALID_CSV_TEMPLATE);
                    }
                }
            } else {
                for (int i = 0, le = params.getImportFields().length; i < le; i++) {
                    if (!titlemap.containsValue(params.getImportFields()[i])) {
                        throw new ExcelImportException(ExcelImportEnum.IS_NOT_A_VALID_CSV_TEMPLATE);
                    }
                }
            }
        } else {
            Collection<ExcelImportEntity> collection = excelParams.values();
            for (ExcelImportEntity excelImportEntity : collection) {
                if (excelImportEntity.isImportField() && !titlemap.containsValue(excelImportEntity.getName())) {
                    LOGGER.error(excelImportEntity.getName() + "必须有,但是没找到");
                    throw new ExcelImportException(ExcelImportEnum.IS_NOT_A_VALID_CSV_TEMPLATE);
                }
            }

            for (int i = 0, le = excelCollection.size(); i < le; i++) {
                ExcelCollectionParams collectionparams = excelCollection.get(i);
                collection = collectionparams.getExcelParams().values();
                for (ExcelImportEntity excelImportEntity : collection) {
                    if (excelImportEntity.isImportField() && !titlemap.containsValue(collectionparams.getExcelName() + "_" + excelImportEntity.getName())) {
                        throw new ExcelImportException(ExcelImportEnum.IS_NOT_A_VALID_CSV_TEMPLATE);
                    }
                }
            }
        }
    }

    private void addListContinue(Object object, ExcelCollectionParams param, List<String> cells, Map<Integer, String> titlemap, String targetId, CsvImportParams params, StringBuilder errorMsg) throws Exception {
        Collection collection = (Collection) PoiReflectorUtil.fromCache(object.getClass()).getValue(object, param.getName());
        Object entity = PoiPublicUtil.createObject(param.getType(), targetId);
        // 是否需要加上这个对象
        boolean isUsed = false;
        for (int i = 0; i < cells.size(); i++) {
            String cell = cells.get(i);
            String titleString = (String) titlemap.get(i);
            if (param.getExcelParams().containsKey(titleString)) {
                try {
                    saveFieldValue(params, entity, cell, param.getExcelParams(), titleString);
                } catch (ExcelImportException e) {
                    // 如果需要去校验就忽略,这个错误,继续执行
                    if (params.isNeedVerify() && ExcelImportEnum.GET_VALUE_ERROR.equals(e.getType())) {
                        errorMsg.append(" ").append(titleString).append(ExcelImportEnum.GET_VALUE_ERROR.getMsg());
                    }
                }
                isUsed = true;
            }
        }
        if (isUsed) {
            collection.add(entity);
        }
    }

    /**
     * 校验数据合法性
     */
    private boolean verifyingDataValidity(Object object, CsvImportParams params, Class<?> pojoClass, StringBuilder fieldErrorMsg) {
        boolean isAdd = true;
        Cell cell = null;
        if (params.isNeedVerify()) {
            String errorMsg = PoiValidationUtil.validation(object, params.getVerifyGroup());
            if (StringUtils.isNotEmpty(errorMsg)) {
                if (object instanceof IExcelModel) {
                    IExcelModel model = (IExcelModel) object;
                    model.setErrorMsg(errorMsg);
                }
                isAdd = false;
                verifyFail = true;
            }
        }
        if (params.getVerifyHandler() != null) {
            ExcelVerifyHandlerResult result = params.getVerifyHandler().verifyHandler(object);
            if (!result.isSuccess()) {
                if (object instanceof IExcelModel) {
                    IExcelModel model = (IExcelModel) object;
                    model.setErrorMsg((StringUtils.isNoneBlank(model.getErrorMsg()) ? model.getErrorMsg() + "," : "") + result.getMsg());
                }
                isAdd = false;
                verifyFail = true;
            }
        }
        if ((params.isNeedVerify() || params.getVerifyHandler() != null) && fieldErrorMsg.length() > 0) {
            if (object instanceof IExcelModel) {
                IExcelModel model = (IExcelModel) object;
                model.setErrorMsg((StringUtils.isNoneBlank(model.getErrorMsg()) ? model.getErrorMsg() + "," : "") + fieldErrorMsg.toString());
            }
            isAdd = false;
            verifyFail = true;
        }
        return isAdd;
    }

    /**
     * 保存字段值(获取值,校验值,追加错误信息)
     */
    private void saveFieldValue(CsvImportParams params, Object object, String cell, Map<String, ExcelImportEntity> excelParams, String titleString) throws Exception {
        if (cell.startsWith(params.getTextMark()) && cell.endsWith(params.getTextMark())) {
            //FIXED 字符串截取时考虑的情况不全面导致的BUG
            cell = cell.substring(params.getTextMark().length(), cell.lastIndexOf(params.getTextMark()));
        }
        Object value = cellValueServer.getValue(params.getDataHandler(), object, cell, excelParams, titleString, params.getDictHandler());
        if (object instanceof Map) {
            if (params.getDataHandler() != null) {
                params.getDataHandler().setMapValue((Map) object, titleString, value);
            } else {
                ((Map) object).put(titleString, value);
            }
        } else {
            setValues(excelParams.get(titleString), object, value);
        }
    }

    /**
     * 获取表格字段列名对应信息
     */
    private Map<Integer, String> getTitleMap(CsvRowReader rows, CsvImportParams params, List<ExcelCollectionParams> excelCollection, Map<String, ExcelImportEntity> excelParams) throws IOException {
        Map<Integer, String> titlemap = new LinkedHashMap<Integer, String>();
        String collectionName = null;
        ExcelCollectionParams collectionParams = null;
        List<String> cellTitle;
        for (int j = 0; j < params.getHeadRows(); j++) {
            cellTitle = rows.readRow();
            if (cellTitle == null) {
                continue;
            }
            for (int i = 0; i < cellTitle.size(); i++) {
                String value = cellTitle.get(i);
                //用以支持重名导入
                if (StringUtils.isNotEmpty(value)) {
                    if (titlemap.containsKey(i)) {
                        collectionName = titlemap.get(i);
                        collectionParams = getCollectionParams(excelCollection, collectionName);
                        titlemap.put(i, collectionName + "_" + value);
                    } else if (StringUtils.isNotEmpty(collectionName) && collectionParams != null && collectionParams.getExcelParams().containsKey(collectionName + "_" + value)) {
                        titlemap.put(i, collectionName + "_" + value);
                    } else {
                        collectionName = null;
                        collectionParams = null;
                    }
                    if (StringUtils.isEmpty(collectionName)) {
                        titlemap.put(i, value);
                    }
                }
            }
        }

        // 处理指定列的情况
        Set<String> keys = excelParams.keySet();
        for (String key : keys) {
            if (key.startsWith("FIXED_")) {
                String[] arr = key.split("_");
                titlemap.put(Integer.parseInt(arr[1]), key);
            }
        }
        return titlemap;
    }

    /**
     * 获取这个名称对应的集合信息
     */
    private ExcelCollectionParams getCollectionParams(List<ExcelCollectionParams> excelCollection, String collectionName) {
        for (ExcelCollectionParams excelCollectionParams : excelCollection) {
            if (collectionName.equals(excelCollectionParams.getExcelName())) {
                return excelCollectionParams;
            }
        }
        return null;
    }

    private static class CsvRowReader {
        private final BufferedReader rows;
        private final CsvImportParams params;

        CsvRowReader(BufferedReader rows, CsvImportParams params) {
            this.rows = rows;
            this.params = params;
        }

        List<String> readRow() throws IOException {
            String line = rows.readLine();
            if (line == null) {
                return null;
            }
            while (hasOpenTextMark(line)) {
                String nextLine = rows.readLine();
                if (nextLine == null) {
                    break;
                }
                line += "\n" + nextLine;
            }
            return parseRow(line);
        }

        private boolean hasOpenTextMark(String line) {
            if (StringUtils.isEmpty(params.getTextMark())) {
                return false;
            }
            char textMark = params.getTextMark().charAt(0);
            boolean inQuotes = false;
            for (int i = 0; i < line.length(); i++) {
                char ch = line.charAt(i);
                if (ch == textMark) {
                    if (inQuotes && i + 1 < line.length() && line.charAt(i + 1) == textMark) {
                        i++;
                    } else {
                        inQuotes = !inQuotes;
                    }
                }
            }
            return inQuotes;
        }

        private List<String> parseRow(String row) {
            List<String> cells = new ArrayList<String>();
            if (row == null) {
                return cells;
            }
            char separator = getSeparator();
            char textMark = StringUtils.isNotEmpty(params.getTextMark()) ? params.getTextMark().charAt(0) : '"';
            boolean inQuotes = false;
            StringBuilder cell = new StringBuilder();
            for (int i = 0; i < row.length(); i++) {
                char ch = row.charAt(i);
                if (ch == textMark) {
                    if (inQuotes && i + 1 < row.length() && row.charAt(i + 1) == textMark) {
                        cell.append(textMark);
                        i++;
                    } else {
                        inQuotes = !inQuotes;
                    }
                } else if (ch == separator && !inQuotes) {
                    cells.add(cell.toString());
                    cell.setLength(0);
                } else {
                    cell.append(ch);
                }
            }
            cells.add(cell.toString());
            return cells;
        }

        private char getSeparator() {
            String spiltMark = params.getSpiltMark();
            if (StringUtils.isNotEmpty(spiltMark)) {
                if (spiltMark.length() == 1) {
                    return spiltMark.charAt(0);
                }
                if ("\\t".equals(spiltMark)) {
                    return '\t';
                }
                if (spiltMark.length() == 2 && spiltMark.charAt(0) == '\\') {
                    return spiltMark.charAt(1);
                }
            }
            return ',';
        }
    }

}
