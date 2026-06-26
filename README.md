# EasyPoi

EasyPoi 是基于 Apache POI 的 Office 文档导入导出工具集，提供 Excel 导出、Excel 模板导出、Excel 导入、Word 模板导出和 Web 导出能力。

## 特性

- 使用注解描述 Excel 列、样式、格式化和校验规则，减少重复代码。
- 支持普通 Excel 导出、大数据量 Excel 导出、模板导出和多 Sheet 导出。
- 支持 Excel 导入，并提供字段校验、错误信息返回和自定义导入处理。
- 支持 Word 模板导出，适合合同、报告等固定版式文档。
- 提供基于 Spring MVC `AbstractView` 的 Web 导出支持。

## 适用场景

| 场景 | 推荐方式 | 主要 API |
| --- | --- | --- |
| 固定列、格式简单、数据量适中的 Excel 导出 | 注解导出 | `ExcelExportUtil.exportExcel(ExportParams, Class<?>, Collection<?>)` |
| 列数量不固定，但格式仍较简单的 Excel 导出 | 自定义列导出 | `ExcelExportUtil.exportExcel(ExportParams, List<ExcelExportEntity>, Collection<?>)` |
| 数据量较大的 Excel 导出 | 大数据量导出 | `ExcelExportUtil.exportBigExcel(...)` |
| 样式较复杂、需要固定模板的 Excel 导出 | 模板导出 | `ExcelExportUtil.exportExcel(TemplateExportParams, Map<String, Object>)` |
| 一次导出多个样式不同的 Sheet | 多 Sheet 模板导出 | `ExcelExportUtil.exportExcel(Map<Integer, Map<String, Object>>, TemplateExportParams)` |
| 同一个模板需要导出多份内容 | 模板克隆导出 | `ExcelExportUtil.exportExcelClone(Map<Integer, List<Map<String, Object>>>, TemplateExportParams)` |
| 模板无法满足自定义页面结构 | HTML 转 Excel | `ExcelXorHtmlUtil.htmlToExcel(String, ExcelType)` |
| 普通 Excel 导入 | 注解导入 | `ExcelImportUtil.importExcel(...)` |
| 需要读取超大 Excel 文件 | SAX 导入 | `SaxReadExcel` 相关能力 |
| 固定版式 Word 文档生成 | Word 模板导出 | `WordExportUtil.exportWord07(...)` |
| Spring MVC 项目中直接下载文件 | Web 导出 | `easypoi-web` 中的视图支持 |

## Maven 使用

当前 4.5.0 版本提供 Spring 5 / Spring Boot 2 可用的 `javax.servlet` 版本。Spring Boot 项目推荐使用 starter，它会自动引入 `easypoi-web`、`easypoi-wps` 和基础导入导出能力。

```xml
<dependency>
    <groupId>top.csaf</groupId>
    <artifactId>easypoi-spring-boot-starter</artifactId>
    <version>4.5.0</version>
</dependency>
```

非 Spring Boot 项目可以按需引入基础模块，`easypoi-annotation` 会随 `easypoi-base` 自动引入。

```xml
<dependency>
    <groupId>top.csaf</groupId>
    <artifactId>easypoi-base</artifactId>
    <version>4.5.0</version>
</dependency>
```

Web 导出场景引入 `easypoi-web`，WPS 接入场景引入 `easypoi-wps`，图表相关功能引入 `easypoi-chart`。

Spring 6 / Spring Boot 3 项目使用后续单独发布的 Jakarta 版本。

如果项目必须继续停留在 Spring 5，并且安全扫描要求使用更高补丁版本，可以在业务项目中排除 `org.springframework:*`，再自行引入 `io.github.duanluan.springframework:*:5.3.42`。

## pom 说明

Word 和 SAX 读取等功能用到的依赖如下：

```xml
<!-- SAX 读取使用 -->
<dependency>
    <groupId>xerces</groupId>
    <artifactId>xercesImpl</artifactId>
    <version>${xerces.version}</version>
    <optional>true</optional>
</dependency>

<!-- Word 使用 -->
<dependency>
    <groupId>org.apache.poi</groupId>
    <artifactId>poi-scratchpad</artifactId>
    <version>${poi.version}</version>
    <optional>true</optional>
</dependency>

<dependency>
    <groupId>org.apache.poi</groupId>
    <artifactId>poi-ooxml-full</artifactId>
    <version>${poi.version}</version>
    <optional>true</optional>
</dependency>

<!-- JSR 303 校验实现 -->
<dependency>
    <groupId>org.hibernate</groupId>
    <artifactId>hibernate-validator</artifactId>
    <version>5.1.3.Final</version>
    <optional>true</optional>
</dependency>

<dependency>
    <groupId>org.apache.bval</groupId>
    <artifactId>org.apache.bval.bundle</artifactId>
    <version>1.1.0</version>
</dependency>
```

## License

本项目使用 Apache License 2.0，详见 [LICENSE](LICENSE)。
