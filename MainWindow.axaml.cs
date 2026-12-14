using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Diagnostics;
using System.IO;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;

namespace PresentationGenerator;

public partial class MainWindow : Window
{
	private readonly UserSettings _settings;
	private string _reportFileName;

	public MainWindow()
	{
		InitializeComponent();
		_settings = UserSettings.Load();
		TemplatePathTextBox.Text = _settings.TemplatePath;
		OutputFolderPathTextBox.Text = _settings.OutputFolderPath;
	}

	private async void BrowseTemplate_Click(object sender, RoutedEventArgs e)
	{
		IReadOnlyList<IStorageFile> files = await StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
		{
			Title = "Select a PowerPoint template",
			AllowMultiple = false,
			FileTypeFilter = new[]
			{
				new FilePickerFileType("PowerPoint presentations") { Patterns = new[] { "*.pptx" } }
			}
		});

		if (files.Count > 0)
			TemplatePathTextBox.Text = files[0].TryGetLocalPath() ?? string.Empty;
	}

	private async void BrowseOutputFolder_Click(object sender, RoutedEventArgs e)
	{
		IReadOnlyList<IStorageFolder> folders = await StorageProvider.OpenFolderPickerAsync(new FolderPickerOpenOptions
		{
			Title = "Select an output folder",
			AllowMultiple = false
		});

		if (folders.Count > 0)
			OutputFolderPathTextBox.Text = folders[0].TryGetLocalPath() ?? string.Empty;
	}

	private void GenerateReport_Click(object sender, RoutedEventArgs e)
	{
		string templatePath = TemplatePathTextBox.Text?.Trim() ?? string.Empty;
		string outputFolderPath = OutputFolderPathTextBox.Text?.Trim() ?? string.Empty;

		if (!File.Exists(templatePath))
		{
			ShowError("Template file does not exist.");
			return;
		}

		if (!Directory.Exists(outputFolderPath))
		{
			ShowError("Output folder does not exist.");
			return;
		}

		_reportFileName = Path.Combine(
			outputFolderPath,
			$"Report_{DateTime.Now:yyyy-MM-ddThhmmss}.pptx");

		try
		{
			File.Copy(templatePath, _reportFileName);
			GenerateReport(_reportFileName);
			StatusTextBlock.Text = $"Report generated: {_reportFileName}";
			OpenReportButton.IsVisible = true;
		}
		catch (Exception exception)
		{
			ShowError(exception.Message);
		}
	}

	private static void GenerateReport(string reportFileName)
	{
		using (PresentationXMLHelper helper = new PresentationXMLHelper(reportFileName))
		{
			helper.SetCurrentSlide(0);
			NameValueCollection nameValues = new NameValueCollection
			{
				{ "INVENTORYDATE", DateTime.Now.ToShortDateString() }
			};
			helper.SubstituteText(nameValues);

			helper.SetCurrentSlide(2);
			helper.SubstituteText(new[] { "2", "2", "2", "6", "0", "0", "20", "493", "9" });

			DataTable scoresTable = new DataTable();
			scoresTable.Columns.Add("Key", typeof(string));
			scoresTable.Columns.Add("Value", typeof(string));
			scoresTable.Rows.Add("1", "23");
			scoresTable.Rows.Add("2", "1");
			scoresTable.Rows.Add("3", "1");
			scoresTable.Rows.Add("4", "0");
			scoresTable.Rows.Add("5", "0");

			helper.SetCurrentSlide(3);
			helper.InsertDataIntoTable(scoresTable);
			string chartWorkbookPath = Path.Combine(AppContext.BaseDirectory, "Template", "Charts.xlsx");
			helper.ReplaceChart(chartWorkbookPath, "Application Complexity");

			DataTable usersTable = new DataTable();
			usersTable.Columns.Add("SlNo", typeof(int));
			usersTable.Columns.Add("UserName", typeof(string));
			usersTable.Columns.Add("LastDataModified", typeof(DateTime));
			usersTable.Columns.Add("Created", typeof(int));
			usersTable.Columns.Add("Edited", typeof(int));

			usersTable.Rows.Add(1, "System Account", DateTime.Now.Subtract(new TimeSpan(2, 0, 0, 0)), 4612, 4589);
			usersTable.Rows.Add(2, "Glen Baguley", DateTime.Now, 2202, 2152);

			helper.SetCurrentSlide(8);
			helper.InsertDataIntoTable(usersTable);
			helper.SetCurrentSlide(5);
			helper.DeleteSlide();
		}
	}

	private void OpenReport_Click(object sender, RoutedEventArgs e)
	{
		try
		{
			Process.Start(new ProcessStartInfo
			{
				FileName = _reportFileName,
				UseShellExecute = true
			});
		}
		catch (Exception exception)
		{
			ShowError(exception.Message);
		}
	}

	private void MainWindow_Closing(object sender, WindowClosingEventArgs e)
	{
		_settings.TemplatePath = TemplatePathTextBox.Text ?? string.Empty;
		_settings.OutputFolderPath = OutputFolderPathTextBox.Text ?? string.Empty;
		try
		{
			_settings.Save();
		}
		catch (Exception exception)
		{
			e.Cancel = true;
			ShowError($"Could not save settings: {exception.Message}");
		}
	}

	private void ShowError(string message)
	{
		StatusTextBlock.Text = $"Error: {message}";
		OpenReportButton.IsVisible = false;
	}
}
