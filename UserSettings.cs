using System;
using System.IO;
using System.Text.Json;

namespace PresentationGenerator;

internal sealed class UserSettings
{
	private static readonly string SettingsFilePath = Path.Combine(
		Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
		"PresentationGenerator",
		"settings.json");

	public string TemplatePath { get; set; } = string.Empty;

	public string OutputFolderPath { get; set; } = string.Empty;

	public static UserSettings Load()
	{
		if (!File.Exists(SettingsFilePath))
			return new UserSettings();

		string json = File.ReadAllText(SettingsFilePath);
		return JsonSerializer.Deserialize<UserSettings>(json) ?? new UserSettings();
	}

	public void Save()
	{
		string directory = Path.GetDirectoryName(SettingsFilePath)
			?? throw new InvalidOperationException("The settings directory could not be determined.");
		Directory.CreateDirectory(directory);
		File.WriteAllText(SettingsFilePath, JsonSerializer.Serialize(this));
	}
}
