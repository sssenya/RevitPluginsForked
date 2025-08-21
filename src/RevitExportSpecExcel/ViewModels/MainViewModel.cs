using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Windows.Input;

using dosymep.SimpleServices;
using dosymep.WPF.Commands;
using dosymep.WPF.ViewModels;

using RevitExportSpecExcel.Models;

namespace RevitExportSpecExcel.ViewModels;

/// <summary>
/// Основная ViewModel главного окна плагина.
/// </summary>
internal class MainViewModel : BaseViewModel {
    private readonly PluginConfig _pluginConfig;
    private readonly RevitRepository _revitRepository;
    private readonly IScheduleExporter _scheduleExporter;
    private readonly ILocalizationService _localizationService;
    private readonly IOpenFolderDialogService _openFolderDialogService;

    private string _errorText;
    private string _targetFolder;
    private bool _saveAllInOneFile;
    private ObservableCollection<ViewScheduleViewModel> _schedules;
    
    /// <summary>
    /// Создает экземпляр основной ViewModel главного окна.
    /// </summary>
    /// <param name="pluginConfig">Настройки плагина.</param>
    /// <param name="revitRepository">Класс доступа к интерфейсу Revit.</param>
    /// <param name="localizationService">Интерфейс доступа к сервису локализации.</param>
    public MainViewModel(
        PluginConfig pluginConfig,
        RevitRepository revitRepository,
        IScheduleExporter scheduleExporter,
        ILocalizationService localizationService,
        IOpenFolderDialogService openFolderDialogService) {

        _pluginConfig = pluginConfig ?? throw new ArgumentNullException(nameof(pluginConfig));
        _revitRepository = revitRepository ?? throw new ArgumentNullException(nameof(revitRepository));
        _scheduleExporter = scheduleExporter ?? throw new ArgumentNullException(nameof(scheduleExporter));
        _localizationService = localizationService ?? throw new ArgumentNullException(nameof(localizationService));
        _openFolderDialogService = openFolderDialogService ?? throw new ArgumentNullException(nameof(openFolderDialogService));

        Schedules = new ObservableCollection<ViewScheduleViewModel>();

        LoadViewCommand = RelayCommand.Create(LoadView);
        AcceptViewCommand = RelayCommand.Create(AcceptView, CanAcceptView);
        BrowseTargetFolderCommand = RelayCommand.Create(BrowseTargetFolder);
    }

    /// <summary>
    /// Команда загрузки главного окна.
    /// </summary>
    public ICommand LoadViewCommand { get; }
    
    /// <summary>
    /// Команда применения настроек главного окна. (запуск плагина)
    /// </summary>
    /// <remarks>В случаях, когда используется немодальное окно, требуется данную команду удалять.</remarks>
    public ICommand AcceptViewCommand { get; }
    public ICommand BrowseTargetFolderCommand { get; }

    /// <summary>
    /// Текст ошибки, который отображается при неверном вводе пользователя.
    /// </summary>
    public string ErrorText {
        get => _errorText;
        set => RaiseAndSetIfChanged(ref _errorText, value);
    }

    public string TargetFolder {
        get => _targetFolder;
        set => RaiseAndSetIfChanged(ref _targetFolder, value);
    }

    public bool SaveAllInOneFile {
        get => _saveAllInOneFile;
        set => RaiseAndSetIfChanged(ref _saveAllInOneFile, value);
    }

    public ObservableCollection<ViewScheduleViewModel> Schedules {
        get => _schedules;
        set => RaiseAndSetIfChanged(ref _schedules, value);
    }

    /// <summary>
    /// Метод загрузки главного окна.
    /// </summary>
    /// <remarks>В данном методе должна происходить загрузка настроек окна, а так же инициализация полей окна.</remarks>
    private void LoadView() {
        LoadConfig();
        LoadSchedules();
    }

    /// <summary>
    /// Метод применения настроек главного окна. (выполнение плагина)
    /// </summary>
    /// <remarks>
    /// В данном методе должны браться настройки пользователя и сохраняться в конфиг, а так же быть основной код плагина.
    /// </remarks>
    private void AcceptView() {
        SaveConfig();
        var selected = Schedules.Where(s => s.IsSelected).Select(s => s.Schedule).ToList();
        var directory = new DirectoryInfo(TargetFolder);
        _scheduleExporter.ExportSchedules(directory, selected, SaveAllInOneFile);
    }

    /// <summary>
    /// Метод проверки возможности выполнения команды применения настроек.
    /// </summary>
    /// <returns>В случае когда true - команда может выполниться, в случае false - нет.</returns>
    /// <remarks>
    /// В данном методе происходит валидация ввода пользователя и уведомление его о неверных значениях.
    /// В методе проверяемые свойства окна должны быть отсортированы в таком же порядке как в окне (сверху-вниз)
    /// </remarks>
    private bool CanAcceptView() {
        if(string.IsNullOrWhiteSpace(TargetFolder) || !Directory.Exists(TargetFolder)) {
            ErrorText = _localizationService.GetLocalizedString("MainWindow.SelectTargetFolder");
            return false;
        }

        if(Schedules is null || !Schedules.Any(s => s.IsSelected)) {
            ErrorText = _localizationService.GetLocalizedString("MainWindow.SelectSchedules");
            return false;
        }

        ErrorText = null;
        return true;
    }

    /// <summary>
    /// Загрузка настроек плагина.
    /// </summary>
    private void LoadConfig() {
        RevitSettings setting = _pluginConfig.GetSettings(_revitRepository.Document);
        TargetFolder = setting?.TargetFolder ?? Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        SaveAllInOneFile = setting?.SaveAllInOneFile ?? true;
    }

    /// <summary>
    /// Сохранение настроек плагина.
    /// </summary>
    private void SaveConfig() {
        RevitSettings setting = _pluginConfig.GetSettings(_revitRepository.Document)
                                ?? _pluginConfig.AddSettings(_revitRepository.Document);

        setting.TargetFolder = TargetFolder;
        setting.SaveAllInOneFile = SaveAllInOneFile;
        _pluginConfig.SaveProjectConfig();
    }

    private void LoadSchedules() {
        var openIds = _revitRepository.GetOpenUIViewIds();
        var active = _revitRepository.ActiveGraphicalView;
        var schedules = _revitRepository.GetAllViewSchedules()
            .Select(s => new ViewScheduleViewModel(s) {
                Group = s.Id == active?.Id ? _localizationService.GetLocalizedString("MainWindow.ActiveSchedule")
                    : openIds.Contains(s.Id) ? _localizationService.GetLocalizedString("MainWindow.OpenedSchedules")
                    : _localizationService.GetLocalizedString("MainWindow.AllSchedules"),
                SortOrder = s.Id == active?.Id ? 1 : openIds.Contains(s.Id) ? 2 : 3,
                IsSelected = s.Id == active?.Id
            })
            .OrderBy(vm => vm.SortOrder)
            .ThenBy(vm => vm.Name)
            .ToList();

        Schedules = new ObservableCollection<ViewScheduleViewModel>(schedules);
    }

    private void BrowseTargetFolder() {
        if(_openFolderDialogService.ShowDialog(TargetFolder)) {
            TargetFolder = _openFolderDialogService.Folder.FullName;
        }
    }
}
