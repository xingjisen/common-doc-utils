package vip.smartxing.utils;

import java.io.FileNotFoundException;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.time.Duration;
import java.util.Objects;
import java.util.concurrent.TimeUnit;

/**
 * PDF 转换工具类。
 *
 * <p>当前通过本机 LibreOffice 将 Word 转换为 PDF。该方案免费、无水印，
 * 但运行环境必须安装 LibreOffice，并且复杂 Word 版式可能和 Microsoft Word 输出存在差异。</p>
 */
public final class PdfUtils {

    private static final String DEFAULT_SOFFICE_COMMAND = "soffice";
    private static final Duration DEFAULT_LIBRE_OFFICE_TIMEOUT = Duration.ofSeconds(60);

    private PdfUtils() {
    }

    /**
     * 使用本机 LibreOffice 将 Word 文档转换为 PDF 文件。
     *
     * <p>该方法会调用默认命令 {@code soffice}，要求 LibreOffice 已安装并且 {@code soffice} 在系统 PATH 中。</p>
     *
     * @param inputPath 源 Word 文档路径
     * @param outputPath PDF 文件输出路径
     * @throws IOException LibreOffice 执行失败、输出文件不存在或文件移动失败时抛出
     * @throws InterruptedException 当前线程等待 LibreOffice 进程时被中断时抛出
     */
    public static void wordToPdfByLibreOffice(String inputPath, String outputPath)
            throws IOException, InterruptedException {
        wordToPdfByLibreOffice(DEFAULT_SOFFICE_COMMAND, inputPath, outputPath, DEFAULT_LIBRE_OFFICE_TIMEOUT);
    }

    /**
     * 使用指定 LibreOffice 命令将 Word 文档转换为 PDF 文件。
     *
     * <p>Windows 可传入 {@code C:/Program Files/LibreOffice/program/soffice.exe}。
     * Linux 通常可直接传入 {@code soffice}。</p>
     *
     * @param sofficeCommand LibreOffice 的 {@code soffice} 或 {@code soffice.exe} 命令路径
     * @param inputPath 源 Word 文档路径
     * @param outputPath PDF 文件输出路径
     * @param timeout LibreOffice 转换超时时间
     * @throws IOException LibreOffice 执行失败、输出文件不存在或文件移动失败时抛出
     * @throws InterruptedException 当前线程等待 LibreOffice 进程时被中断时抛出
     */
    public static void wordToPdfByLibreOffice(String sofficeCommand, String inputPath, String outputPath,
                                              Duration timeout) throws IOException, InterruptedException {
        Objects.requireNonNull(sofficeCommand, "sofficeCommand must not be null");
        Objects.requireNonNull(inputPath, "inputPath must not be null");
        Objects.requireNonNull(outputPath, "outputPath must not be null");
        Objects.requireNonNull(timeout, "timeout must not be null");

        Path input = Path.of(inputPath);
        Path output = Path.of(outputPath);
        Path outputDirectory = output.toAbsolutePath().getParent();
        if (outputDirectory == null) {
            outputDirectory = Path.of(".").toAbsolutePath();
        }
        Files.createDirectories(outputDirectory);

        Process process = new ProcessBuilder(
                sofficeCommand,
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                outputDirectory.toString(),
                input.toAbsolutePath().toString()
        ).redirectErrorStream(true).start();

        boolean finished = process.waitFor(timeout.toMillis(), TimeUnit.MILLISECONDS);
        if (!finished) {
            process.destroyForcibly();
            throw new IOException("LibreOffice conversion timed out after " + timeout.toSeconds() + " seconds");
        }
        if (process.exitValue() != 0) {
            String processOutput = new String(process.getInputStream().readAllBytes());
            throw new IOException("LibreOffice conversion failed, exit code "
                    + process.exitValue() + ": " + processOutput);
        }

        Path generatedPdf = outputDirectory.resolve(getBaseName(input.getFileName().toString()) + ".pdf");
        if (!Files.exists(generatedPdf)) {
            throw new FileNotFoundException("LibreOffice output not found: " + generatedPdf);
        }
        if (!generatedPdf.toAbsolutePath().normalize().equals(output.toAbsolutePath().normalize())) {
            Files.move(generatedPdf, output, StandardCopyOption.REPLACE_EXISTING);
        }
    }

    private static String getBaseName(String fileName) {
        int dotIndex = fileName.lastIndexOf('.');
        if (dotIndex <= 0) {
            return fileName;
        }
        return fileName.substring(0, dotIndex);
    }
}
