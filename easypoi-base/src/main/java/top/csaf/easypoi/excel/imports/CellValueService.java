/**
 * Copyright 2013-2015 JueYue (qrb.jueyue@gmail.com)
 * <p>
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 * <p>
 * http://www.apache.org/licenses/LICENSE-2.0
 * <p>
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */
package top.csaf.easypoi.excel.imports;

import top.csaf.easypoi.excel.entity.params.ExcelImportEntity;
import top.csaf.easypoi.excel.entity.sax.SaxReadCellEntity;
import top.csaf.easypoi.exception.excel.ExcelImportException;
import top.csaf.easypoi.exception.excel.enums.ExcelImportEnum;
import top.csaf.easypoi.handler.inter.IExcelDataHandler;
import top.csaf.easypoi.handler.inter.IExcelDictHandler;
import top.csaf.easypoi.util.PoiPublicUtil;
import top.csaf.easypoi.util.PoiReflectorUtil;
import org.apache.commons.lang3.StringUtils;
import org.apache.commons.lang3.time.DateUtils;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.lang.reflect.Method;
import java.lang.reflect.ParameterizedType;
import java.lang.reflect.Type;
import java.math.BigDecimal;
import java.sql.Time;
import java.sql.Timestamp;
import java.text.ParseException;
import java.text.SimpleDateFormat;
import java.time.LocalDate;
import java.time.ZoneId;
import java.time.DateTimeException;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Date;
import java.util.List;
import java.util.Map;
import java.util.TimeZone;

/**
 * Cell 取值服务
 * 判断类型处理数据 1.判断Excel中的类型 2.根据replace替换值 3.handler处理数据 4.判断返回类型转化数据返回
 *
 * @author JueYue
 * 2014年6月26日 下午10:42:28
 */
public class CellValueService {

    private static final Logger LOGGER = LoggerFactory.getLogger(CellValueService.class);

    /**
     * 获取单元格内的值
     *
     * @param cell
     * @param entity
     * @return
     */
    private Object getCellValue(String classFullName, Cell cell, ExcelImportEntity entity) {
        if (cell == null) {
            return "";
        }
        Object result = null;
        if ("class java.util.Date".equals(classFullName)
                || "class java.sql.Date".equals(classFullName)
                || ("class java.sql.Time").equals(classFullName)
                || ("class java.time.Instant").equals(classFullName)
                || ("class java.time.LocalDate").equals(classFullName)
                || ("class java.time.LocalDateTime").equals(classFullName)
                || ("class java.time.OffsetDateTime").equals(classFullName)
                || ("class java.time.ZonedDateTime").equals(classFullName)
                || ("class java.sql.Timestamp").equals(classFullName)) {
            //FIX: 单元格yyyyMMdd数字时候使用 cell.getDateCellValue() 解析出的日期错误
            if (CellType.NUMERIC == cell.getCellType()) {
                if (DateUtil.isCellDateFormatted(cell)) {
                    result = DateUtil.getJavaDate(cell.getNumericCellValue());
                } else {
                    Object numericValue = readNumericCell(cell);
                    result = getDateData(entity, numericValue instanceof Double
                            ? PoiPublicUtil.doubleToString((Double) numericValue)
                            : String.valueOf(numericValue));
                }
            } else {
                String val = "";
                try {
                    val = cell.getStringCellValue();
                } catch (Exception e) {
                    return null;
                }

                result = getDateData(entity, val);
                if (result == null) {
                    return null;
                }
            }
            if (result == null) {
                return null;
            }
            if (("class java.time.Instant").equals(classFullName)) {
                result = ((Date) result).toInstant();
            } else if (("class java.time.LocalDate").equals(classFullName)) {
                ZoneId zoneId = getZoneId(entity);
                result = ((Date) result).toInstant().atZone(zoneId).toLocalDate();
            } else if (("class java.time.LocalDateTime").equals(classFullName)) {
                ZoneId zoneId = getZoneId(entity);
                result = ((Date) result).toInstant().atZone(zoneId).toLocalDateTime();
            } else if (("class java.time.OffsetDateTime").equals(classFullName)) {
                ZoneId zoneId = getZoneId(entity);
                result = ((Date) result).toInstant().atZone(zoneId).toOffsetDateTime();
            }  else if (("class java.time.ZonedDateTime").equals(classFullName)) {
                ZoneId zoneId = getZoneId(entity);
                result = ((Date) result).toInstant().atZone(zoneId);
            }  else if (("class java.sql.Date").equals(classFullName)) {
                result = new java.sql.Date(((Date) result).getTime());
            } else if (("class java.sql.Time").equals(classFullName)) {
                result = new Time(((Date) result).getTime());
            } else if (("class java.sql.Timestamp").equals(classFullName)) {
                result = new Timestamp(((Date) result).getTime());
            }
        } else {
            switch (cell.getCellType()) {
                case STRING:
                    result = cell.getRichStringCellValue() == null ? ""
                            : cell.getRichStringCellValue().getString();
                    break;
                case NUMERIC:
                    result = readNumericCell(cell);
                    if (DateUtil.isCellDateFormatted(cell)) {
                        if ("class java.lang.String".equals(classFullName)) {
                            if (StringUtils.isNotEmpty(entity.getFormat()) && cell.getDateCellValue() != null) {
                                SimpleDateFormat format = new SimpleDateFormat(entity.getFormat());
                                result = format.format(cell.getDateCellValue());
                            }
                        } else if ("class java.lang.Object".equals(classFullName)) {
                            result = DateUtil.getJavaDate(cell.getNumericCellValue());
                        }
                    }
                    break;
                case BOOLEAN:
                    result = Boolean.toString(cell.getBooleanCellValue());
                    break;
                case BLANK:
                    break;
                case ERROR:
                    break;
                case FORMULA:
                    try {
                        result = readNumericCell(cell);
                    } catch (Exception e1) {
                        try {
                            result = cell.getRichStringCellValue() == null ? ""
                                    : cell.getRichStringCellValue().getString();
                        } catch (Exception e2) {
                            throw new RuntimeException("获取公式类型的单元格失败", e2);
                        }
                    }
                    break;
                default:
                    break;
            }
        }
        return result;
    }

    private Object readNumericCell(Cell cell) {
        double value  = cell.getNumericCellValue();
        if (value == Math.rint(value)) {
            if (value >= Integer.MIN_VALUE && value <= Integer.MAX_VALUE) {
                return (int) value;
            }
            if (value >= Long.MIN_VALUE && value <= Long.MAX_VALUE) {
                return (long) value;
            }
        }
        return value;
    }

    /**
     * 获取日期类型数据
     *
     * @param entity
     * @param value
     * @return
     * @author JueYue
     * 2013年11月26日
     */
    private Date getDateData(ExcelImportEntity entity, String value) {
        if (StringUtils.isNotEmpty(entity.getFormat()) && StringUtils.isNotEmpty(value)) {
            SimpleDateFormat format = new SimpleDateFormat(entity.getFormat());
            if (StringUtils.isNotEmpty(entity.getTimezone())) {
                format.setTimeZone(TimeZone.getTimeZone(entity.getTimezone()));
            }
            try {
                return format.parse(value);
            } catch (ParseException e) {
                try {
                    return DateUtil.getJavaDate(Double.parseDouble(value));
                } catch (NumberFormatException ex) {
                    LOGGER.error("时间格式化失败,格式化:{},值:{}", entity.getFormat(), value);
                    throw new ExcelImportException(ExcelImportEnum.GET_VALUE_ERROR);
                }
            }
        }
        return null;
    }

    private ZoneId getZoneId(ExcelImportEntity entity) {
        if (StringUtils.isNotEmpty(entity.getTimezone())) {
            try {
                return ZoneId.of(entity.getTimezone());
            } catch (DateTimeException e) {
                return TimeZone.getTimeZone(entity.getTimezone()).toZoneId();
            }
        }
        return ZoneId.systemDefault();
    }

    /**
     * 获取cell的值
     *
     * @param object
     * @param cell
     * @param excelParams
     * @param titleString
     * @param dictHandler
     */
    public Object getValue(IExcelDataHandler<?> dataHandler, Object object, Object cell,
                           Map<String, ExcelImportEntity> excelParams,
                           String titleString, IExcelDictHandler dictHandler) throws Exception {

        ExcelImportEntity entity        = excelParams.get(titleString);
        SetterParameterType parameterType = new SetterParameterType();
        if (!(object instanceof Map)) {
            parameterType = this.resolveSetterParameterType(entity);
        }
        Object result = null;
        if(cell instanceof Cell){
            result = this.getCellValue(parameterType.classFullName, (Cell) cell, entity);
        }else{
            result = cell;
        }
        if (entity != null) {
            result = this.handlerSuffix(entity.getSuffix(), result);
            result = this.replaceValue(entity.getReplace(), result);
            if (dictHandler != null && StringUtils.isNoneBlank(entity.getDict())) {
                result = dictHandler.toValue(entity.getDict(), object, entity.getName(), result);
            }
        }
        result = this.handlerValue(dataHandler, object, result, titleString);
        return this.getValueByType(parameterType, result, entity);
    }

    /**
     * 获取cell值
     *
     * @param dataHandler
     * @param object
     * @param cellEntity
     * @param excelParams
     * @param titleString
     * @return
     */
    public Object getValue(IExcelDataHandler<?> dataHandler, Object object,
                           SaxReadCellEntity cellEntity, Map<String, ExcelImportEntity> excelParams,
                           String titleString) {
        ExcelImportEntity entity = excelParams.get(titleString);
        SetterParameterType parameterType = this.resolveSetterParameterType(entity);
        Object result        = cellEntity.getValue();
        result = this.handlerSuffix(entity.getSuffix(), result);
        result = this.replaceValue(entity.getReplace(), result);
        result = this.handlerValue(dataHandler, object, result, titleString);
        return this.getValueByType(parameterType, result, entity);
    }

    private SetterParameterType resolveSetterParameterType(ExcelImportEntity entity) {
        Method setMethod = entity.getMethods() != null && entity.getMethods().size() > 0
                ? entity.getMethods().get(entity.getMethods().size() - 1) : entity.getMethod();
        Type[] ts = setMethod.getGenericParameterTypes();
        SetterParameterType parameterType = new SetterParameterType();
        parameterType.classFullName = ts[0].toString();
        parameterType.clazz = this.resolveClass(ts[0]);
        if (List.class.equals(parameterType.clazz) && ts[0] instanceof ParameterizedType) {
            Type elementType = ((ParameterizedType) ts[0]).getActualTypeArguments()[0];
            parameterType.listElementClass = this.resolveClass(elementType);
        }
        return parameterType;
    }

    private Class resolveClass(Type type) {
        if (type instanceof Class) {
            return (Class) type;
        }
        if (type instanceof ParameterizedType) {
            Type rawType = ((ParameterizedType) type).getRawType();
            if (rawType instanceof Class) {
                return (Class) rawType;
            }
        }
        return null;
    }

    /**
     * 把后缀删除掉
     *
     * @param result
     * @param suffix
     * @return
     */
    private Object handlerSuffix(String suffix, Object result) {
        if (StringUtils.isNotEmpty(suffix) && result != null
                && result.toString().endsWith(suffix)) {
            String temp = result.toString();
            return temp.substring(0, temp.length() - suffix.length());
        }
        return result;
    }

    /**
     * 根据返回类型获取返回值
     *
     * @param classFullName
     * @param result
     * @param entity
     * @param clazz
     * @return
     */
    private Object getValueByType(SetterParameterType parameterType, Object result, ExcelImportEntity entity) {
        try {
            String classFullName = parameterType.classFullName;
            Class clazz = parameterType.clazz;
            //过滤空和空字符串,如果基本类型null会在上层抛出,这里就不处理了
            if (result == null || StringUtils.isBlank(result.toString())) {
                return null;
            }
            if ("class java.util.Date".equals(classFullName) && result instanceof String) {
                return DateUtils.parseDate(result.toString(), entity.getFormat());
            }
            if ("class java.lang.Boolean".equals(classFullName) || "boolean".equals(classFullName)) {
                return Boolean.valueOf(String.valueOf(result));
            }
            if ("class java.lang.Double".equals(classFullName) || "double".equals(classFullName)) {
                return Double.valueOf(String.valueOf(result));
            }
            if ("class java.lang.Long".equals(classFullName) || "long".equals(classFullName)) {
                try {
                    return Long.valueOf(String.valueOf(result));
                } catch (Exception e) {
                    //格式错误的时候,就用double,然后获取Int值
                    return Double.valueOf(String.valueOf(result)).longValue();
                }
            }
            if ("class java.lang.Float".equals(classFullName) || "float".equals(classFullName)) {
                return Float.valueOf(String.valueOf(result));
            }
            if ("class java.lang.Integer".equals(classFullName) || "int".equals(classFullName)) {
                try {
                    return Integer.valueOf(String.valueOf(result));
                } catch (Exception e) {
                    //格式错误的时候,就用double,然后获取Int值
                    return Double.valueOf(String.valueOf(result)).intValue();
                }
            }
            if ("class java.math.BigDecimal".equals(classFullName)) {
                return new BigDecimal(String.valueOf(result));
            }
            if ("class java.lang.String".equals(classFullName)) {
                //针对String 类型,但是Excel获取的数据却不是String,比如Double类型,防止科学计数法
                if (result instanceof String) {
                    return result;
                }
                // double类型防止科学计数法
                if (result instanceof Double) {
                    return PoiPublicUtil.doubleToString((Double) result);
            }
            return String.valueOf(result);
        }
        if (List.class.equals(clazz) && result instanceof List) {
            return result;
        }
        if (List.class.equals(clazz) && this.isSupportedListElementClass(parameterType.listElementClass)) {
            return this.convertListValue(String.valueOf(result), entity, parameterType.listElementClass);
        }
        if (clazz != null && clazz.isEnum()) {
            if (StringUtils.isNotEmpty(entity.getEnumImportMethod())) {
                return PoiReflectorUtil.fromCache(clazz).execEnumStaticMethod(entity.getEnumImportMethod(), result);
                } else {
                    return Enum.valueOf(clazz, result.toString());
                }
            }
            return result;
        } catch (Exception e) {
            LOGGER.error(e.getMessage(), e);
            throw new ExcelImportException(ExcelImportEnum.GET_VALUE_ERROR);
        }
    }

    private boolean isSupportedListElementClass(Class clazz) {
        return clazz == null || Object.class.equals(clazz) || Date.class.equals(clazz) || String.class.equals(clazz) || Boolean.class.equals(clazz) || Double.class.equals(clazz)
                || Long.class.equals(clazz) || Float.class.equals(clazz) || Integer.class.equals(clazz)
                || BigDecimal.class.equals(clazz) || (clazz != null && clazz.isEnum());
    }

    private List<Object> convertListValue(String value, ExcelImportEntity entity, Class elementClass) {
        List<Object> values = new ArrayList<Object>();
        String[] splitValues = value.split(",");
        Class convertedElementClass = elementClass == null || Object.class.equals(elementClass) ? String.class : elementClass;
        for (String splitValue : splitValues) {
            SetterParameterType elementType = new SetterParameterType();
            elementType.classFullName = convertedElementClass.toString();
            elementType.clazz = convertedElementClass;
            values.add(this.getValueByType(elementType, splitValue, entity));
        }
        return values;
    }

    private static class SetterParameterType {
        private String classFullName = "class java.lang.Object";
        private Class clazz;
        private Class listElementClass;
    }

    /**
     * 调用处理接口处理值
     *
     * @param dataHandler
     * @param object
     * @param result
     * @param titleString
     * @return
     */
    @SuppressWarnings({"unchecked", "rawtypes"})
    private Object handlerValue(IExcelDataHandler dataHandler, Object object, Object result,
                                String titleString) {
        if (dataHandler == null || dataHandler.getNeedHandlerFields() == null
                || dataHandler.getNeedHandlerFields().length == 0) {
            return result;
        }
        List<String> handlerList = Arrays.asList(dataHandler.getNeedHandlerFields());
        if (handlerList.contains(titleString)) {
            return dataHandler.importHandler(object, titleString, result);
        }
        return result;
    }

    /**
     * 替换值
     *
     * @param replace
     * @param result
     * @return
     */
    private Object replaceValue(String[] replace, Object result) {
        if (replace != null && replace.length > 0) {
            String   temp = String.valueOf(result);
            String[] tempArr;
            for (int i = 0; i < replace.length; i++) {
                tempArr = replace[i].split("_");
                if (temp.equals(tempArr[0])) {
                    return tempArr[1];
                }
            }
        }
        return result;
    }
}
