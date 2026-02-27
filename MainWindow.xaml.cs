/*
 * Copyright 2026 Lucian Li
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *     http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */

using System;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Microsoft.Win32;

using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using NPOI.HSSF.UserModel;
using NPOI.XSSF.UserModel;
using NPOI.SS.UserModel;
using Spire.Doc;
using System.Threading.Tasks;
using System.Collections.Generic;

namespace DocxToXlsx;

public partial class MainWindow : Window
{
    private string _selectedFile = string.Empty;
    private string _outputDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
    
    public MainWindow()
    {
        InitializeComponent();
        OutputPathTextBox.Text = _outputDirectory;
    }
    
    private void DropArea_Drop(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
        {
            string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
            if (files.Length > 0)
            {
                string file = files[0];
                if (IsValidWordFile(file))
                {
                    LoadFile(file);
                }
                else
                {
                    MessageBox.Show("请选择有效的 Word 文件 (.doc, .docx)", "文件格式错误", MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            }
        }
        ResetDropAreaStyle();
    }
    
    private void DropArea_DragEnter(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
        {
            string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
            if (files.Length > 0 && IsValidWordFile(files[0]))
            {
                DropArea.Background = new SolidColorBrush(System.Windows.Media.Color.FromRgb(232, 245, 232));
                e.Effects = DragDropEffects.Copy;
            }
            else
            {
                e.Effects = DragDropEffects.None;
            }
        }
        else
        {
            e.Effects = DragDropEffects.None;
        }
    }
    
    private void DropArea_DragLeave(object sender, DragEventArgs e)
    {
        ResetDropAreaStyle();
    }
    
    private void DropArea_Click(object sender, RoutedEventArgs e)
    {
        var openFileDialog = new OpenFileDialog
        {
            Filter = "Word 文件|*.doc;*.docx|所有文件|*.*",
            Title = "选择 Word 文件"   
        };
        
        if (openFileDialog.ShowDialog() == true)
        {
            LoadFile(openFileDialog.FileName);
        }
    }
    
    private void BrowseButton_Click(object sender, RoutedEventArgs e)
    {
        // 使用OpenFileDialog作为文件夹选择器
        var dialog = new OpenFileDialog
        {
            Title = "选择输出目录",
            Filter = "文件夹|*",
            ValidateNames = false,
            CheckFileExists = false,
            CheckPathExists = true,
            FileName = "选择文件夹"
        };
        
        if (dialog.ShowDialog() == true)
        {
            // 获取选择的文件夹路径
            string? directoryPath = System.IO.Path.GetDirectoryName(dialog.FileName);
            if (!string.IsNullOrEmpty(directoryPath))
            {
                try
                {
                    // 路径安全检查
                    string sanitizedPath = SanitizePath(directoryPath);
                    _outputDirectory = sanitizedPath;
                    OutputPathTextBox.Text = _outputDirectory;
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"路径无效: {ex.Message}", "错误", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }
    }
    
    private async void ConvertButton_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrEmpty(_selectedFile)) return;
        
        ConvertButton.IsEnabled = false;
        StatusText.Text = "正在转换...";
        
        // 显示进度条
        ProgressPanel.Visibility = Visibility.Visible;
        ProgressBar.Value = 0;
        ProgressText.Text = "0%";
        
        try
        {
            // 验证输出目录
            string validatedOutputDir = ValidateOutputDirectory(_outputDirectory);
            if (validatedOutputDir != _outputDirectory)
            {
                _outputDirectory = validatedOutputDir;
                OutputPathTextBox.Text = _outputDirectory;
                MessageBox.Show("输出目录已调整到安全位置", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            
            // 检查写入权限
            if (!HasWritePermission(validatedOutputDir))
            {
                throw new Exception("没有足够的权限写入输出目录，请选择其他目录。");
            }
            
            string outputFileName = Path.GetFileNameWithoutExtension(_selectedFile);
            string outputFile;
            
            // 创建进度报告
            var progress = new Progress<int>(value =>
            {
                Dispatcher.Invoke(() =>
                {
                    ProgressBar.Value = value;
                    ProgressText.Text = $"{value}%";
                });
            });
            
            if (FormatComboBox.SelectedIndex == 0) // XLSX
            {
                outputFile = Path.Combine(validatedOutputDir, $"{outputFileName}.xlsx");
                await ExportToExcel(_selectedFile, outputFile, true, progress);
            }
            else // XLS
            {
                outputFile = Path.Combine(validatedOutputDir, $"{outputFileName}.xls");
                await ExportToExcel(_selectedFile, outputFile, false, progress);
            }
            
            StatusText.Text = $"转换完成: {outputFile}";
            MessageBox.Show($"文件已成功转换并保存到:\n{outputFile}", "转换完成", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            StatusText.Text = "转换失败";
            string errorMessage = ex.Message;
            
            // 提供更友好的错误信息
            if (errorMessage.Contains("The process cannot access the file"))
            {
                errorMessage = "文件被其他程序占用，请关闭相关程序后重试。";
            }
            else if (errorMessage.Contains("Could not find file"))
            {
                errorMessage = "找不到指定的文件。";
            }
            else if (errorMessage.Contains("End of Central Directory record could not be found"))
            {
                errorMessage = "Word文档格式不正确或已损坏，请检查文件是否完整。";
            }
            else if (errorMessage.Contains("The specified package is not valid"))
            {
                errorMessage = "Word文档格式不正确，请确保选择的是有效的.doc或.docx文件。";
            }
            
            MessageBox.Show($"转换过程中发生错误:\n{errorMessage}", "错误", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            // 隐藏进度条
            ProgressPanel.Visibility = Visibility.Collapsed;
            ConvertButton.IsEnabled = true;
        }
    }
    
    private void LoadFile(string filePath)
    {
        try
        {
            // 路径安全检查
            string sanitizedPath = SanitizePath(filePath);
            
            // 最简化的文件验证
            if (!File.Exists(sanitizedPath))
            {
                MessageBox.Show("文件不存在。", "错误", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }
                
            _selectedFile = sanitizedPath;
            var fileInfo = new FileInfo(sanitizedPath);
                    
            FileNameText.Text = Path.GetFileName(sanitizedPath);
            FileSizeText.Text = $"文件大小: {GetFileSizeString(fileInfo.Length)}";
            StatusText.Text = "文件已加载，准备转换";
            ConvertButton.IsEnabled = true;
                    
            //切换显示区域
            DropArea.Visibility = Visibility.Collapsed;
            FileInfoPanel.Visibility = Visibility.Visible;
        }
        catch (Exception ex)
        {
            MessageBox.Show($"文件加载失败: {ex.Message}", "错误", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }
            
    private void ClearButton_Click(object sender, RoutedEventArgs e)
    {
        _selectedFile = string.Empty;
        ConvertButton.IsEnabled = false;
                
        //切换显示区域
        DropArea.Visibility = Visibility.Visible;
        FileInfoPanel.Visibility = Visibility.Collapsed;
    }
    
    private static bool IsValidWordFile(string filePath)
    {
        string? extension = Path.GetExtension(filePath)?.ToLower();
        if (extension != ".doc" && extension != ".docx")
        {
            return false;
        }
        
        // 验证文件内容合法性
        return IsValidWordFileContent(filePath);
    }
    
    private static bool IsValidWordFileContent(string filePath)
    {
        try
        {
            using (var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read))
            {
                byte[] buffer = new byte[8];
                int bytesRead = stream.Read(buffer, 0, 8);
                
                if (bytesRead < 4)
                {
                    return false;
                }
                
                // 检查docx文件的PK头（ZIP格式）
                if (buffer[0] == 0x50 && buffer[1] == 0x4B && buffer[2] == 0x03 && buffer[3] == 0x04)
                {
                    return true;
                }
                
                // 检查doc文件的文件头
                // DOC文件头标识：D0 CF 11 E0 A1 B1 1A E1
                if (buffer[0] == 0xD0 && buffer[1] == 0xCF && buffer[2] == 0x11 && buffer[3] == 0xE0 &&
                    buffer[4] == 0xA1 && buffer[5] == 0xB1 && buffer[6] == 0x1A && buffer[7] == 0xE1)
                {
                    return true;
                }
            }
        }
        catch
        {
            // 文件无法读取，视为无效
        }
        
        return false;
    }
    
    private void ResetDropAreaStyle()
    {
        DropArea.Background = new SolidColorBrush(System.Windows.Media.Color.FromRgb(250, 250, 250));
    }
    
    private static string SanitizePath(string path)
    {
        // 规范化路径，移除路径遍历字符
        string fullPath = Path.GetFullPath(path);
        
        // 检查路径是否包含非法字符
        foreach (char c in Path.GetInvalidPathChars())
        {
            if (fullPath.Contains(c))
            {
                throw new Exception("路径包含非法字符");
            }
        }
        
        return fullPath;
    }
    
    private static bool HasWritePermission(string directoryPath)
    {
        try
        {
            // 尝试在目录中创建一个临时文件
            string testFile = Path.Combine(directoryPath, Path.GetRandomFileName());
            File.Create(testFile).Dispose();
            File.Delete(testFile);
            return true;
        }
        catch
        {
            return false;
        }
    }
    
    private static string ValidateOutputDirectory(string directoryPath)
    {
        // 允许的目录列表
        List<string> allowedDirectories = new List<string>
        {
            Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "DocxToXlsx")
        };
        
        // 规范化路径
        string fullPath = SanitizePath(directoryPath);
        
        // 检查路径是否在允许的范围内
        foreach (string allowedDir in allowedDirectories)
        {
            if (fullPath.StartsWith(allowedDir, StringComparison.OrdinalIgnoreCase))
            {
                return fullPath;
            }
        }
        
        // 如果不在允许范围内，使用默认目录
        string defaultDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "DocxToXlsx");
        if (!Directory.Exists(defaultDir))
        {
            Directory.CreateDirectory(defaultDir);
        }
        return defaultDir;
    }
    
    private static string GetFileSizeString(long bytes)
    {
        if (bytes < 1024) return $"{bytes} B";
        if (bytes < 1024 * 1024) return $"{bytes / 1024.0:F1} KB";
        return $"{bytes / (1024.0 * 1024.0):F1} MB";
    }
    
    private static async Task ExportToExcel(string inputPath, string outputPath, bool isXlsx, IProgress<int> progress)
    {
        await Task.Run(() =>
        {
            try
            {
                // 验证输入文件
                if (!File.Exists(inputPath))
                {
                    throw new Exception("找不到指定的Word文件。");
                }
                
                // 验证文件扩展名
                string extension = Path.GetExtension(inputPath).ToLower();
                if (extension != ".doc" && extension != ".docx")
                {
                    throw new Exception("请选择有效的Word文件(.doc或.docx)。");
                }
                
                var outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
                
                if (File.Exists(outputPath))
                {
                    File.Delete(outputPath);
                }
                
                // 处理doc文件：转换为docx
                progress?.Report(10);
                string processedPath = inputPath;
                if (extension == ".doc")
                {
                    processedPath = ConvertDocToDocx(inputPath);
                    progress?.Report(30);
                }
                
                // 读取Word文档内容
                progress?.Report(40);
                var documentContent = ReadWordDocument(processedPath);
                progress?.Report(60);
                
                // 如果是转换的文件，清理临时文件
                if (processedPath != inputPath)
                {
                    try
                    {
                        File.Delete(processedPath);
                    }
                    catch { }
                }
                
                if (isXlsx)
                {
                    // 使用ClosedXML处理xlsx格式
                    using var workbook = new XLWorkbook();
                    var worksheet = workbook.AddWorksheet("Sheet1");
                    
                    // 填充数据
                    FillWorksheet(worksheet, documentContent);
                    progress?.Report(80);
                    
                    // 自动调整列宽
                    worksheet.Columns().AdjustToContents();
                    
                    // 保存Excel文件
                    workbook.SaveAs(outputPath);
                    progress?.Report(100);
                }
                else
                {
                    // 使用NPOI处理xls格式
                    var workbook = new HSSFWorkbook();
                    try
                    {
                        var worksheet = workbook.CreateSheet("Sheet1");
                        
                        // 填充数据
                        FillWorksheetNPOI(worksheet, documentContent);
                        progress?.Report(80);
                        
                        // 自动调整列宽
                        for (int i = 0; i < documentContent.MaxColumns; i++)
                        {
                            worksheet.AutoSizeColumn(i);
                        }
                        
                        // 保存Excel文件
                        using var fileStream = new FileStream(outputPath, FileMode.Create);
                        workbook.Write(fileStream);
                        progress?.Report(100);
                    }
                    finally
                    {
                        workbook.Dispose();
                    }
                }
            }
            catch (Exception ex)
            {
                // 处理敏感错误信息
                string errorMessage = ex.Message;
                
                // 替换敏感信息
                if (errorMessage.Contains("path"))
                {
                    errorMessage = "文件路径错误，请检查文件是否存在。";
                }
                else if (errorMessage.Contains("permission"))
                {
                    errorMessage = "没有足够的权限执行此操作。";
                }
                else if (errorMessage.Contains("memory"))
                {
                    errorMessage = "内存不足，请尝试处理较小的文件。";
                }
                
                throw new Exception(errorMessage);
            }
        });
    }
    
    private static string ConvertDocToDocx(string docPath)
    {
        // 创建临时的docx文件路径
        string docxPath = Path.ChangeExtension(Path.GetTempFileName(), ".docx");
        
        try
        {
            // 使用Spire.Doc读取doc文件并保存为docx
            var document = new Spire.Doc.Document();
            document.LoadFromFile(docPath);
            document.SaveToFile(docxPath, Spire.Doc.FileFormat.Docx);
            document.Dispose();
            
            return docxPath;
        }
        catch (Exception ex)
        {
            // 清理临时文件
            try
            {
                if (File.Exists(docxPath))
                {
                    File.Delete(docxPath);
                }
            }
            catch { }
            
            // 处理敏感错误信息
            string errorMessage = "转换doc文件到docx时出错";
            if (ex.Message.Contains("evaluation"))
            {
                errorMessage += "(请注意：使用评估版Spire.Doc可能会有水印)";
            }
            
            throw new Exception(errorMessage);
        }
    }
    
    private static DocumentContent ReadWordDocument(string inputPath)
    {
        var content = new DocumentContent();
        
        using var wordDoc = WordprocessingDocument.Open(inputPath, false);
        var mainPart = wordDoc.MainDocumentPart;
        if (mainPart == null || mainPart.Document == null || mainPart.Document.Body == null)
        {
            throw new Exception("Word文档格式不正确，无法读取内容。");
        }
        
        var body = mainPart.Document.Body;
        
        // 处理段落（只处理直接在body下的段落，避免重复）
        foreach (var paragraph in body.Elements<Paragraph>())
        {
            string text = GetParagraphText(paragraph);
            if (!string.IsNullOrEmpty(text))
            {
                content.Paragraphs.Add(text);
            }
        }
        
        // 处理表格（只处理直接在body下的表格，避免重复）
            var tables = body.Elements<DocumentFormat.OpenXml.Wordprocessing.Table>();
            if (tables.Any())
            {
                // 添加一个空行作为分隔
                if (content.Paragraphs.Count > 0)
                {
                    content.Paragraphs.Add(string.Empty);
                }
                
                foreach (var table in tables)
                {
                    var tableData = new List<List<string>>();
                    int maxColumns = 0;
                    
                    // 处理表格行
                    foreach (var tableRow in table.Elements<DocumentFormat.OpenXml.Wordprocessing.TableRow>())
                    {
                        var rowData = new List<string>();
                        
                        // 处理表格列
                        foreach (var tableCell in tableRow.Elements<DocumentFormat.OpenXml.Wordprocessing.TableCell>())
                        {
                            string cellText = string.Empty;
                            foreach (var cellParagraph in tableCell.Elements<DocumentFormat.OpenXml.Wordprocessing.Paragraph>())
                            {
                                cellText += GetParagraphText(cellParagraph) + "\n";
                            }
                            cellText = cellText.Trim();
                            rowData.Add(cellText);
                        }
                        
                        tableData.Add(rowData);
                        maxColumns = Math.Max(maxColumns, rowData.Count);
                    }
                    
                    content.Tables.Add(tableData);
                    content.MaxColumns = Math.Max(content.MaxColumns, maxColumns);
                }
            }
        
        return content;
    }
    
    private static void FillWorksheet(IXLWorksheet worksheet, DocumentContent content)
    {
        int row = 1;
        int col = 1;
        
        // 填充段落
        foreach (var paragraph in content.Paragraphs)
        {
            if (!string.IsNullOrEmpty(paragraph))
            {
                worksheet.Cell(row, col).Value = paragraph;
                row++;
            }
        }
        
        // 填充表格
        foreach (var table in content.Tables)
        {
            int startRow = row;
            
            foreach (var tableRow in table)
            {
                int currentCol = 1;
                
                foreach (var cellText in tableRow)
                {
                    worksheet.Cell(startRow, currentCol).Value = cellText;
                    currentCol++;
                }
                
                startRow++;
            }
            
            row = startRow + 1;
        }
    }
    
    private static void FillWorksheetNPOI(ISheet worksheet, DocumentContent content)
    {
        int rowIndex = 0;
        
        // 填充段落
        foreach (var paragraph in content.Paragraphs)
        {
            if (!string.IsNullOrEmpty(paragraph))
            {
                var row = worksheet.CreateRow(rowIndex);
                row.CreateCell(0).SetCellValue(paragraph);
                rowIndex++;
            }
        }
        
        // 填充表格
        foreach (var table in content.Tables)
        {
            foreach (var tableRow in table)
            {
                var row = worksheet.CreateRow(rowIndex);
                int cellIndex = 0;
                
                foreach (var cellText in tableRow)
                {
                    row.CreateCell(cellIndex).SetCellValue(cellText);
                    cellIndex++;
                }
                
                rowIndex++;
            }
            
            rowIndex++;
        }
    }
    
    private class DocumentContent
    {
        public List<string> Paragraphs { get; set; }
        public List<List<List<string>>> Tables { get; set; }
        public int MaxColumns { get; set; }
        
        public DocumentContent()
        {
            Paragraphs = [];
            Tables = [];
            MaxColumns = 1;
        }
    }
    
    private static string GetParagraphText(DocumentFormat.OpenXml.Wordprocessing.Paragraph paragraph)
    {
        string text = string.Empty;
        foreach (var run in paragraph.Elements<DocumentFormat.OpenXml.Wordprocessing.Run>())
        {
            foreach (var textElement in run.Elements<DocumentFormat.OpenXml.Wordprocessing.Text>())
            {
                text += textElement.Text;
            }
        }
        return text.Trim();
    }
    
    private void TitleBar_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
    {
        if (e.ClickCount == 2)
        {
            if (WindowState == WindowState.Normal)
                WindowState = WindowState.Maximized;
            else
                WindowState = WindowState.Normal;
        }
        else
        {
            DragMove();
        }
    }
    
    private void MinimizeButton_Click(object sender, RoutedEventArgs e)
    {
        WindowState = WindowState.Minimized;
    }
    
    private void CloseButton_Click(object sender, RoutedEventArgs e)
    {
        Close();
    }
}