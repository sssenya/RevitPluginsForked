using Autodesk.Revit.DB;

using dosymep.WPF.ViewModels;

namespace RevitExportSpecExcel.ViewModels {
    internal class ViewScheduleViewModel : BaseViewModel {
        public ViewScheduleViewModel(ViewSchedule schedule) {
            Schedule = schedule;
        }

        public ViewSchedule Schedule { get; }

        public string Name => Schedule?.Name;

        public bool IsSelected { get; set; }
        public string Group { get; set; }
        public int SortOrder { get; set; }
    }
}


