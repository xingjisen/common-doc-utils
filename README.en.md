# common-doc-utils

Java 17 document utilities for rendering Word documents and converting Word to PDF.

## Features

- `WordUtils`: Word document generation.
- `PdfUtils`: Word to PDF conversion.
- Render `.docx` templates with poi-tl.
- Render FreeMarker text templates into simple `.docx` documents.
- Convert Word to PDF with LibreOffice for a free, watermark-free option.

## Maven

This project requires Java 17.

```xml
<dependency>
    <groupId>vip.smartxing</groupId>
    <artifactId>common-doc-utils</artifactId>
    <version>1.0.0</version>
</dependency>
```

## Runtime Requirements

Word generation does not require additional native software.

Word to PDF conversion uses LibreOffice, so LibreOffice must be installed on the server:

- Windows: usually `C:/Program Files/LibreOffice/program/soffice.exe`
- Linux: make sure the `soffice` command is available

If Word documents contain Chinese text, install Chinese fonts on Linux servers to avoid incorrect PDF fonts.

## Word Generation

### Render a poi-tl Word template

Template file `templates/report.docx` can contain poi-tl placeholders:

```text
Title: {{title}}
Author: {{author}}
```

Usage:

```java
import vip.smartxing.utils.WordUtils;

import java.util.Map;

byte[] docx = WordUtils.renderPoiTlTemplateToBytes(
        "templates/report.docx",
        Map.of("title", "Monthly Report", "author", "Smart Xing")
);

WordUtils.renderPoiTlTemplateToFile(
        "templates/report.docx",
        Map.of("title", "Monthly Report"),
        "target/report.docx"
);
```

### Read a template from an input stream

Use this when templates come from classpath resources, object storage, databases, or uploaded files:

```java
import vip.smartxing.utils.WordUtils;

import java.io.InputStream;
import java.util.Map;

try (InputStream template = getClass().getClassLoader()
        .getResourceAsStream("templates/report.docx")) {
    byte[] docx = WordUtils.renderPoiTlTemplateToBytes(
            template,
            Map.of("title", "Monthly Report")
    );
}
```

### Write directly to an output stream

```java
import vip.smartxing.utils.WordUtils;

import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Map;

try (OutputStream output = Files.newOutputStream(Path.of("target/report.docx"))) {
    WordUtils.renderPoiTlTemplate(
            "templates/report.docx",
            Map.of("title", "Monthly Report"),
            output
    );
}
```

### Render a template from the classpath

If the template is stored under the consuming application's `src/main/resources`, render it from the classpath:

```java
import vip.smartxing.utils.WordUtils;

import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Map;

try (OutputStream output = Files.newOutputStream(Path.of("target/report.docx"))) {
    WordUtils.renderPoiTlTemplateFromClasspath(
            "templates/report.docx",
            Map.of("title", "Monthly Report"),
            output
    );
}
```

### Render a FreeMarker text template to Word

```java
import vip.smartxing.utils.WordUtils;

import java.util.Map;

byte[] docx = WordUtils.renderFreemarkerTextToWordBytes(
        "templates",
        "notice.ftl",
        Map.of("name", "Alice")
);

WordUtils.renderFreemarkerTextToWordFile(
        "templates",
        "notice.ftl",
        Map.of("name", "Alice"),
        "target/notice.docx"
);
```

FreeMarker rendering writes the rendered text into a simple Word document. For complex layouts,
tables, images, or rich formatting, prefer a poi-tl `.docx` template.

### Write plain text to a simple Word file

Use this when no template is needed and the Word document only contains simple body text:

```java
import vip.smartxing.utils.WordUtils;

WordUtils.writeTextToWordFile(
        "This is test content.",
        "target/simple.docx"
);
```

## Word To PDF

### Convert with LibreOffice

This option is free and watermark-free, but LibreOffice must be installed and `soffice` must be
available in the system PATH.

```java
import vip.smartxing.utils.PdfUtils;

PdfUtils.wordToPdfByLibreOffice(
        "target/report.docx",
        "target/report.pdf"
);
```

If `soffice` is not in PATH, pass the full command path:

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

LibreOffice handles common documents well, but complex Word layouts, custom fonts, headers,
footers, and tables of contents may differ from Microsoft Word output.
