using System.Collections.Generic;
using System.IO;

using Autodesk.Revit.DB;

namespace RevitExportSpecExcel.Models {
    internal interface IScheduleExporter {
        void ExportSchedules(
            DirectoryInfo targetDirectory,
            IReadOnlyList<ViewSchedule> schedules,
            bool saveAllInOneFile);
    }
}


