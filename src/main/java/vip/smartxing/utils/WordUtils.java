package vip.smartxing.utils;

import com.deepoove.poi.XWPFTemplate;
import freemarker.template.Configuration;
import freemarker.template.Template;
import freemarker.template.TemplateException;
import freemarker.template.TemplateExceptionHandler;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.io.StringWriter;
import java.io.Writer;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Map;
import java.util.Objects;

/**
 * Word 文档生成工具类。
 *
 * <p>该工具类不依赖 Spring、Jakarta EE 等 Web 框架，只负责 Word 模板渲染和简单 Word 文档生成。
 * Word 转 PDF 请使用 {@link PdfUtils}。</p>
 */
public final class WordUtils {

    private static final String DEFAULT_CHARSET = "UTF-8";

    private WordUtils() {
    }

    /**
     * 使用 poi-tl 渲染 Word 模板，并返回生成后的 Word 字节数组。
     *
     * @param templatePath poi-tl {@code .docx} 模板路径
     * @param data 模板渲染数据
     * @return 生成后的 Word 文档字节数组
     * @throws IOException 模板读取失败或文档写出失败时抛出
     */
    public static byte[] renderPoiTlTemplateToBytes(String templatePath, Map<String, Object> data) throws IOException {
        Objects.requireNonNull(templatePath, "templatePath must not be null");
        Objects.requireNonNull(data, "data must not be null");

        XWPFTemplate template = XWPFTemplate.compile(templatePath).render(data);
        try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
            template.write(outputStream);
            return outputStream.toByteArray();
        } finally {
            template.close();
        }
    }

    /**
     * 使用 poi-tl 从输入流读取 Word 模板，并返回生成后的 Word 字节数组。
     *
     * <p>适合模板来自 classpath、对象存储、数据库或上传文件的场景。</p>
     *
     * @param templateStream poi-tl {@code .docx} 模板输入流
     * @param data 模板渲染数据
     * @return 生成后的 Word 文档字节数组
     * @throws IOException 模板读取失败或文档写出失败时抛出
     */
    public static byte[] renderPoiTlTemplateToBytes(InputStream templateStream, Map<String, Object> data)
            throws IOException {
        Objects.requireNonNull(templateStream, "templateStream must not be null");
        Objects.requireNonNull(data, "data must not be null");

        XWPFTemplate template = XWPFTemplate.compile(templateStream).render(data);
        try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
            template.write(outputStream);
            return outputStream.toByteArray();
        } finally {
            template.close();
        }
    }

    /**
     * 使用 poi-tl 渲染本地路径中的 Word 模板，并将生成后的文档直接写入输出流。
     *
     * @param templatePath poi-tl {@code .docx} 模板路径
     * @param data 模板渲染数据
     * @param outputStream 生成后的 Word 文档输出流
     * @throws IOException 模板读取失败或文档写出失败时抛出
     */
    public static void renderPoiTlTemplate(String templatePath, Map<String, Object> data, OutputStream outputStream)
            throws IOException {
        Objects.requireNonNull(templatePath, "templatePath must not be null");
        Objects.requireNonNull(data, "data must not be null");
        Objects.requireNonNull(outputStream, "outputStream must not be null");

        XWPFTemplate template = XWPFTemplate.compile(templatePath).render(data);
        try {
            template.write(outputStream);
        } finally {
            template.close();
        }
    }

    /**
     * 使用 poi-tl 渲染 classpath 中的 Word 模板，并将生成后的文档直接写入输出流。
     *
     * @param classpathTemplate 模板的 classpath 路径，例如 {@code templates/contract.docx}
     * @param data 模板渲染数据
     * @param outputStream 生成后的 Word 文档输出流
     * @throws IOException 模板不存在、读取失败或文档写出失败时抛出
     */
    public static void renderPoiTlTemplateFromClasspath(String classpathTemplate, Map<String, Object> data,
                                                        OutputStream outputStream) throws IOException {
        Objects.requireNonNull(classpathTemplate, "classpathTemplate must not be null");
        Objects.requireNonNull(data, "data must not be null");
        Objects.requireNonNull(outputStream, "outputStream must not be null");

        try (InputStream templateStream = WordUtils.class.getClassLoader().getResourceAsStream(classpathTemplate)) {
            if (templateStream == null) {
                throw new FileNotFoundException("Classpath template not found: " + classpathTemplate);
            }
            XWPFTemplate template = XWPFTemplate.compile(templateStream).render(data);
            try {
                template.write(outputStream);
            } finally {
                template.close();
            }
        }
    }

    /**
     * 使用 poi-tl 渲染 Word 模板，并将生成后的文档写入指定文件。
     *
     * @param templatePath poi-tl {@code .docx} 模板路径
     * @param data 模板渲染数据
     * @param outputPath 生成后的 {@code .docx} 文件输出路径
     * @throws IOException 模板读取失败或输出文件写入失败时抛出
     */
    public static void renderPoiTlTemplateToFile(String templatePath, Map<String, Object> data, String outputPath)
            throws IOException {
        Objects.requireNonNull(outputPath, "outputPath must not be null");
        Path output = Path.of(outputPath);
        createParentDirectories(output);
        Files.write(output, renderPoiTlTemplateToBytes(templatePath, data));
    }

    /**
     * 兼容旧方法名的 poi-tl 模板渲染方法，等价于 {@link #renderPoiTlTemplateToBytes(String, Map)}。
     *
     * @param templatePath poi-tl {@code .docx} 模板路径
     * @param wordData 模板渲染数据
     * @return 生成后的 Word 文档字节数组
     * @throws IOException 渲染失败时抛出
     */
    public static byte[] generateWord(String templatePath, Map<String, Object> wordData) throws IOException {
        return renderPoiTlTemplateToBytes(templatePath, wordData);
    }

    /**
     * 使用 FreeMarker 渲染文本模板，并将渲染后的文本写入一个简单的 Word 文档。
     *
     * <p>该方法适合模板结果是纯文本的场景。如果需要复杂 Word 版式、表格、图片或富文本格式，
     * 建议使用 poi-tl 的 {@code .docx} 模板。</p>
     *
     * @param templateDirectory FreeMarker 模板所在目录
     * @param templateName FreeMarker 模板文件名
     * @param data 模板渲染数据
     * @return 生成后的 Word 文档字节数组
     * @throws IOException 模板读取失败或 Word 文档写出失败时抛出
     * @throws TemplateException FreeMarker 渲染失败时抛出
     */
    public static byte[] renderFreemarkerTextToWordBytes(String templateDirectory, String templateName,
                                                         Map<String, Object> data)
            throws IOException, TemplateException {
        Objects.requireNonNull(templateDirectory, "templateDirectory must not be null");
        Objects.requireNonNull(templateName, "templateName must not be null");
        Objects.requireNonNull(data, "data must not be null");

        String content = renderFreemarkerText(templateDirectory, templateName, data);
        try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream();
             XWPFDocument document = new XWPFDocument()) {
            XWPFParagraph paragraph = document.createParagraph();
            XWPFRun run = paragraph.createRun();
            run.setText(content);
            document.write(outputStream);
            return outputStream.toByteArray();
        }
    }

    /**
     * 使用 FreeMarker 渲染文本模板，并将生成后的 Word 文档写入指定文件。
     *
     * @param templateDirectory FreeMarker 模板所在目录
     * @param templateName FreeMarker 模板文件名
     * @param data 模板渲染数据
     * @param outputPath 生成后的 {@code .docx} 文件输出路径
     * @throws IOException 模板读取失败或输出文件写入失败时抛出
     * @throws TemplateException FreeMarker 渲染失败时抛出
     */
    public static void renderFreemarkerTextToWordFile(String templateDirectory, String templateName,
                                                      Map<String, Object> data, String outputPath)
            throws IOException, TemplateException {
        Objects.requireNonNull(outputPath, "outputPath must not be null");
        Path output = Path.of(outputPath);
        createParentDirectories(output);
        Files.write(output, renderFreemarkerTextToWordBytes(templateDirectory, templateName, data));
    }

    /**
     * 兼容旧方法名的 FreeMarker 文本模板渲染方法，等价于
     * {@link #renderFreemarkerTextToWordBytes(String, String, Map)}。
     *
     * @param wordModePath FreeMarker 模板所在目录
     * @param wordModeFile FreeMarker 模板文件名
     * @param wordData 模板渲染数据
     * @return 生成后的 Word 文档字节数组
     * @throws IOException 渲染失败时抛出
     * @throws TemplateException FreeMarker 渲染失败时抛出
     */
    public static byte[] downloadWord(String wordModePath, String wordModeFile, Map<String, Object> wordData)
            throws IOException, TemplateException {
        return renderFreemarkerTextToWordBytes(wordModePath, wordModeFile, wordData);
    }

    /**
     * 将一段普通文本写入简单的 Word 文档，并保存到指定文件。
     *
     * @param content Word 文档正文内容
     * @param outputPath 生成后的 {@code .docx} 文件输出路径
     * @throws IOException 输出文件写入失败时抛出
     */
    public static void writeTextToWordFile(String content, String outputPath) throws IOException {
        Objects.requireNonNull(content, "content must not be null");
        Objects.requireNonNull(outputPath, "outputPath must not be null");

        Path output = Path.of(outputPath);
        createParentDirectories(output);
        try (OutputStream outputStream = Files.newOutputStream(output);
             XWPFDocument document = new XWPFDocument()) {
            XWPFParagraph paragraph = document.createParagraph();
            XWPFRun run = paragraph.createRun();
            run.setText(content);
            document.write(outputStream);
        }
    }

    private static String renderFreemarkerText(String templateDirectory, String templateName,
                                               Map<String, Object> data)
            throws IOException, TemplateException {
        Configuration configuration = new Configuration(Configuration.VERSION_2_3_34);
        configuration.setDirectoryForTemplateLoading(new File(templateDirectory));
        configuration.setDefaultEncoding(DEFAULT_CHARSET);
        configuration.setTemplateExceptionHandler(TemplateExceptionHandler.RETHROW_HANDLER);
        configuration.setLogTemplateExceptions(false);
        configuration.setWrapUncheckedExceptions(true);

        Template template = configuration.getTemplate(templateName, DEFAULT_CHARSET);
        try (Writer writer = new StringWriter()) {
            template.process(data, writer);
            return writer.toString();
        }
    }

    private static void createParentDirectories(Path output) throws IOException {
        Path parent = output.toAbsolutePath().getParent();
        if (parent != null) {
            Files.createDirectories(parent);
        }
    }
}
