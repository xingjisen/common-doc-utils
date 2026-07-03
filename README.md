# common-doc-utils

[English](README.en.md)

基于 Java 17 的文档处理工具包，主要用于 Word 模板渲染和 Word 转 PDF。

## 功能

- `WordUtils`：负责 Word 生成。
- `PdfUtils`：负责 Word 转 PDF。
- 使用 poi-tl 渲染 `.docx` Word 模板。
- 使用 FreeMarker 渲染文本模板，并生成简单的 `.docx` 文档。
- 使用 LibreOffice 免费转换 Word 到 PDF，无水印。

## Maven 引用

本项目要求 Java 17。

```xml
<dependency>
    <groupId>vip.smartxing</groupId>
    <artifactId>common-doc-utils</artifactId>
    <version>1.0.0</version>
</dependency>
```

## 运行环境要求

生成 Word 不需要额外安装软件。

Word 转 PDF 使用 LibreOffice，需要在服务端安装 LibreOffice：

- Windows：安装后通常为 `C:/Program Files/LibreOffice/program/soffice.exe`
- Linux：确保 `soffice` 命令可用

如果 Word 中包含中文，Linux 服务端建议安装中文字体，否则 PDF 字体可能不正确。

## Word 生成

### 使用 poi-tl 渲染 Word 模板

模板文件 `templates/report.docx` 中可以写 poi-tl 占位符，例如：

```text
标题：{{title}}
作者：{{author}}
```

调用示例：

```java
import vip.smartxing.utils.WordUtils;

import java.util.Map;

byte[] docx = WordUtils.renderPoiTlTemplateToBytes(
        "templates/report.docx",
        Map.of("title", "月度报告", "author", "Smart Xing")
);

WordUtils.renderPoiTlTemplateToFile(
        "templates/report.docx",
        Map.of("title", "月度报告"),
        "target/report.docx"
);
```

### 从输入流读取模板

适合模板来自 classpath、对象存储、数据库或上传文件的场景：

```java
import vip.smartxing.utils.WordUtils;

import java.io.InputStream;
import java.util.Map;

try (InputStream template = getClass().getClassLoader()
        .getResourceAsStream("templates/report.docx")) {
    byte[] docx = WordUtils.renderPoiTlTemplateToBytes(
            template,
            Map.of("title", "月度报告")
    );
}
```

### 直接写入输出流

```java
import vip.smartxing.utils.WordUtils;

import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Map;

try (OutputStream output = Files.newOutputStream(Path.of("target/report.docx"))) {
    WordUtils.renderPoiTlTemplate(
            "templates/report.docx",
            Map.of("title", "月度报告"),
            output
    );
}
```

### 从 classpath 渲染模板

如果模板放在业务项目的 `src/main/resources` 下，可以直接从 classpath 渲染：

```java
import vip.smartxing.utils.WordUtils;

import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Map;

try (OutputStream output = Files.newOutputStream(Path.of("target/report.docx"))) {
    WordUtils.renderPoiTlTemplateFromClasspath(
            "templates/report.docx",
            Map.of("title", "月度报告"),
            output
    );
}
```

### 使用 FreeMarker 文本模板生成 Word

```java
import vip.smartxing.utils.WordUtils;

import java.util.Map;

byte[] docx = WordUtils.renderFreemarkerTextToWordBytes(
        "templates",
        "notice.ftl",
        Map.of("name", "张三")
);

WordUtils.renderFreemarkerTextToWordFile(
        "templates",
        "notice.ftl",
        Map.of("name", "张三"),
        "target/notice.docx"
);
```

FreeMarker 方法会把模板渲染结果作为纯文本写入一个简单 Word 文档。
如果你需要复杂版式、表格、图片或富文本格式，建议使用 poi-tl 的 `.docx` 模板。

### 直接写入普通文本生成 Word

不需要模板，适合生成只有简单正文内容的 Word 文件：

```java
import vip.smartxing.utils.WordUtils;

WordUtils.writeTextToWordFile(
        "这是一段测试内容",
        "target/simple.docx"
);
```

## Word 转 PDF

### 使用 LibreOffice 转换

该方式免费、无水印，但需要运行环境安装 LibreOffice，并确保 `soffice` 在系统 PATH 中。

```java
import vip.smartxing.utils.PdfUtils;

PdfUtils.wordToPdfByLibreOffice(
        "target/report.docx",
        "target/report.pdf"
);
```

如果 `soffice` 不在 PATH 中，可以传入完整路径：

```java
import vip.smartxing.utils.PdfUtils;

import java.time.Duration;

PdfUtils.wordToPdfByLibreOffice(
        "C:/Program Files/LibreOffice/program/soffice.exe",
        "target/report.docx",
        "target/report.pdf",
        Duration.ofSeconds(60)
);
```

注意：LibreOffice 对常见文档转换效果不错，但复杂 Word 版式、特殊字体、页眉页脚、目录等内容可能和 Microsoft Word 有差异。
