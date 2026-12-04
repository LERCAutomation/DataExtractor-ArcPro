// The DataTools are a suite of ArcGIS Pro addins used to extract, sync
// and manage biodiversity information from ArcGIS Pro and SQL Server
// based on pre-defined or user specified criteria.
//
// Copyright © 2024-25 Andy Foy Consulting.
//
// This file is part of DataTools suite of programs.
//
// DataTools are free software: you can redistribute it and/or modify
// them under the terms of the GNU General Public License as published by
// the Free Software Foundation, either version 3 of the License, or
// (at your option) any later version.
//
// DataTools are distributed in the hope that it will be useful,
// but WITHOUT ANY WARRANTY; without even the implied warranty of
// MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
// GNU General Public License for more details.
//
// You should have received a copy of the GNU General Public License
// along with with program.  If not, see <http://www.gnu.org/licenses/>.

using ArcGIS.Desktop.Framework;
using ArcGIS.Desktop.Framework.Contracts;
using ArcGIS.Desktop.Internal.Framework.Controls;
using ArcGIS.Desktop.Mapping;
using DataTools;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using MessageBox = ArcGIS.Desktop.Framework.Dialogs.MessageBox;

namespace DataExtractor.UI
{
    internal class PaneHeader2ViewModel : PanelViewModelBase, INotifyPropertyChanged
    {
        #region Enums

        /// <summary>
        /// An enumeration of the different options for the selection.
        /// </summary>
        public enum SelectionTypeOptions
        {
            SpatialOnly,
            TagsOnly,
            SpatialAndTags
        };

        #endregion Enums

        #region Constants

        private const string _displayName = "DataExtractor";
        private const string _addInId = "{2ad6fcf5-1ab0-41b3-a4aa-ace372bc7139}";

        // Maximum time (in milliseconds) to wait for a post-process script.
        private const int _scriptTimeoutMs = 5 * 60 * 1000;

        #endregion Constants

        #region Fields

        private readonly DockpaneMainViewModel _dockPane;

        private bool _extractErrors;

        private string _logFilePath;
        private string _logFile;

        private string _defaultPath;
        private string _partnerFolder;
        private string _gdbName;
        private string _arcGISFolder;
        private string _csvFolder;
        private string _txtFolder;

        // SQL table fields.
        private string _sdeFile;

        private string _defaultSchema;
        private string _targetSchema;
        private string _objectsTable;

        private string _spatialStoredProcedure;
        private string _subsetStoredProcedure;
        private string _clearSpatialStoredProcedure;
        private string _includeWildcard;
        private string _excludeWildcard;

        // Output suffix fields.
        private string _outputPointSuffix;
        private string _outputPolySuffix;

        // Partner table fields.
        private string _partnerTable;

        private string _partnerColumn;
        private string _shortColumn;
        private string _notesColumn;
        private string _activeColumn;
        private string _formatColumn;
        private string _exportColumn;
        private string _sqlTableColumn;
        private string _sqlFilesColumn;
        private string _mapFilesColumn;
        private string _tagsColumn;
        private string _spatialColumn;

        private List<Partner> _partners;
        private List<SQLLayer> _sqlLayers;
        private List<MapLayer> _mapLayers;

        private List<SQLLayer> _sqlXMLLayersList;

        private List<string> _sqlTableNames;

        private List<MapLayer> _openMapLayersList;
        private List<string> _closedMapLayersList;

        private int _defaultSelectType;
        private string _exclusionClause;
        private bool? _defaultApplyExclusionClause;
        private bool? _defaultUseCentroids;
        private bool? _defaultUploadToServer;

        private string _userID;

        private string _dateDD;
        private string _dateMM;
        private string _dateMMM;
        private string _dateMMMM;
        private string _dateYY;
        private double _dateQtr;
        private string _dateQQ;
        private string _dateYYYY;
        private string _dateFFFF;

        private long _pointCount = 0;
        private long _polyCount = 0;
        private long _tableCount = 0;

        private int _extractCnt;
        private int _extractTot;

        private readonly DataExtractorConfig _toolConfig;
        private MapFunctions _mapFunctions;
        private SQLServerFunctions _sqlFunctions;

        #endregion Fields

        #region ViewModelBase Members

        public override string DisplayName
        {
            get { return _displayName; }
        }

        #endregion ViewModelBase Members

        #region Creator

        /// <summary>
        /// Set the global variables.
        /// </summary>
        /// <param name="dockPane"></param>
        /// <param name="toolConfig"></param>
        public PaneHeader2ViewModel(DockpaneMainViewModel dockPane, DataExtractorConfig toolConfig)
        {
            _dockPane = dockPane;

            // Return if no config object passed.
            if (toolConfig == null) return;

            // Set the config object.
            _toolConfig = toolConfig;

            InitializeComponent();
        }

        /// <summary>
        /// Initialise the extract pane.
        /// </summary>
        private void InitializeComponent()
        {
            // Create a new map functions object.
            _mapFunctions = new();

            // Get the relevant config file settings.
            _logFilePath = _toolConfig.LogFilePath;

            _spatialStoredProcedure = _toolConfig.SpatialStoredProcedure;
            _subsetStoredProcedure = _toolConfig.SubsetStoredProcedure;
            _clearSpatialStoredProcedure = _toolConfig.ClearSpatialStoredProcedure;

            _outputPointSuffix = _toolConfig.OutputPointSuffix;
            _outputPolySuffix = _toolConfig.OutputPolySuffix;

            _defaultPath = _toolConfig.DefaultPath;
            _partnerFolder = _toolConfig.PartnerFolder;
            _gdbName = _toolConfig.GDBName;
            _arcGISFolder = _toolConfig.ArcGISFolder;
            _csvFolder = _toolConfig.CSVFolder;
            _txtFolder = _toolConfig.TXTFolder;

            _defaultSchema = _toolConfig.DatabaseSchema;
            _targetSchema = _defaultSchema;
            _objectsTable = _toolConfig.ObjectsTable;

            _includeWildcard = _toolConfig.IncludeWildcard;
            _excludeWildcard = _toolConfig.ExcludeWildcard;

            _pauseMap = _toolConfig.PauseMap;

            _partnerTable = _toolConfig.PartnerTable;
            _partnerColumn = _toolConfig.PartnerColumn;
            _shortColumn = _toolConfig.ShortColumn;
            _notesColumn = _toolConfig.NotesColumn;
            _activeColumn = _toolConfig.ActiveColumn;
            _formatColumn = _toolConfig.FormatColumn;
            _exportColumn = _toolConfig.ExportColumn;
            _sqlTableColumn = _toolConfig.SQLTableColumn;
            _sqlFilesColumn = _toolConfig.SQLFilesColumn;
            _mapFilesColumn = _toolConfig.MapFilesColumn;
            _tagsColumn = _toolConfig.TagsColumn;
            _spatialColumn = _toolConfig.SpatialColumn;

            _selectionTypeList = _toolConfig.SelectTypeOptions;
            _defaultSelectType = _toolConfig.DefaultSelectType; ;

            _exclusionClause = _toolConfig.ExclusionClause;
            _defaultApplyExclusionClause = _toolConfig.DefaultApplyExclusionClause;
            _defaultUseCentroids = _toolConfig.DefaultUseCentroids;
            _defaultUploadToServer = _toolConfig.DefaultUploadToServer;
        }

        #endregion Creator

        #region Controls Enabled

        /// <summary>
        /// Is the list of partners enabled?
        /// </summary>
        public bool PartnersListEnabled
        {
            get
            {
                return ((_dockPane.ProcessStatus == null)
                    && (_partnersList != null));
            }
        }

        /// <summary>
        /// Is the list of SQL layers enabled?
        /// </summary>
        public bool SQLLayersListEnabled
        {
            get
            {
                return ((_dockPane.ProcessStatus == null)
                    && (_sqlLayersList != null));
            }
        }

        /// <summary>
        /// Is the list of Map layers enabled?
        /// </summary>
        public bool MapLayersListEnabled
        {
            get
            {
                return ((_dockPane.ProcessStatus == null)
                    && (_mapLayersList != null));
            }
        }

        /// <summary>
        /// Is the list of selection type options enabled?
        /// </summary>
        public bool SelectionTypeListEnabled
        {
            get
            {
                return ((_dockPane.ProcessStatus == null)
                    && (_selectionTypeList != null));
            }
        }

        /// <summary>
        /// Are the options enabled?
        /// </summary>
        public bool OptionsEnabled
        {
            get
            {
                return (_dockPane.ProcessStatus == null);
            }
        }

        /// <summary>
        /// Can the run button be pressed?
        /// </summary>
        public bool RunButtonEnabled
        {
            get
            {
                return ((_dockPane.ProcessStatus == null)
                    && (_partnersList != null)
                    && (_partnersList.Where(p => p.IsSelected).Any())
                    && (((_sqlLayersList != null)
                    && (_sqlLayersList.Where(p => p.IsSelected).Any()))
                    || ((_mapLayersList != null)
                    && (_mapLayersList.Where(p => p.IsSelected).Any())))
                    && (_defaultSelectType <= 0 || _selectionType != null));
            }
        }

        #endregion Controls Enabled

        #region Controls Visibility

        /// <summary>
        /// Is the PartnersList expand button visible.
        /// </summary>
        public Visibility PartnersListExpandButtonVisibility
        {
            get
            {
                if ((_partnersList == null) || (_partnersList.Count < 9))
                    return Visibility.Hidden;
                else
                    return Visibility.Visible;
            }
        }

        /// <summary>
        /// Is the SQLLayersList expand button visible.
        /// </summary>
        public Visibility SQLLayersListExpandButtonVisibility
        {
            get
            {
                if ((_sqlLayersList == null) || (_sqlLayersList.Count < 9))
                    return Visibility.Hidden;
                else
                    return Visibility.Visible;
            }
        }

        /// <summary>
        /// Is the MapLayersList expand button visible.
        /// </summary>
        public Visibility MapLayersListExpandButtonVisibility
        {
            get
            {
                if ((_mapLayersList == null) || (_mapLayersList.Count < 9))
                    return Visibility.Hidden;
                else
                    return Visibility.Visible;
            }
        }

        /// <summary>
        /// Is the extract apply exclusion clause check box visible.
        /// </summary>
        public Visibility ApplyExclusionClauseVisibility
        {
            get
            {
                if (!_defaultApplyExclusionClause == null)
                    return Visibility.Collapsed;
                else
                    return Visibility.Visible;
            }
        }

        /// <summary>
        /// Is the use centroids check box visible.
        /// </summary>
        public Visibility UseCentroidsVisibility
        {
            get
            {
                if (!_defaultUseCentroids == null)
                    return Visibility.Collapsed;
                else
                    return Visibility.Visible;
            }
        }

        /// <summary>
        /// Is the upload to server check box visible.
        /// </summary>
        public Visibility UploadToServerVisibility
        {
            get
            {
                if (!_defaultUploadToServer == null)
                    return Visibility.Collapsed;
                else
                    return Visibility.Visible;
            }
        }

        #endregion Controls Visibility

        #region Message

        private string _message;

        /// <summary>
        /// The message to display on the form.
        /// </summary>
        public string Message
        {
            get
            {
                return _message;
            }
            set
            {
                _message = value;
                OnPropertyChanged(nameof(HasMessage));
                OnPropertyChanged(nameof(Message));
            }
        }

        private MessageType _messageLevel;

        /// <summary>
        /// The type of message; Error, Warning, Confirmation, Information
        /// </summary>
        public MessageType MessageLevel
        {
            get
            {
                return _messageLevel;
            }
            set
            {
                _messageLevel = value;
                OnPropertyChanged(nameof(MessageLevel));
            }
        }

        /// <summary>
        /// Is there a message to display?
        /// </summary>
        public Visibility HasMessage
        {
            get
            {
                if (_dockPane.ProcessStatus != null
                || string.IsNullOrEmpty(_message))
                    return Visibility.Collapsed;
                else
                    return Visibility.Visible;
            }
        }

        /// <summary>
        /// Show the message with the required icon (message type).
        /// </summary>
        /// <param name="msg"></param>
        /// <param name="messageLevel"></param>
        public void ShowMessage(string msg, MessageType messageLevel)
        {
            MessageLevel = messageLevel;
            Message = msg;
        }

        /// <summary>
        /// Clear the form messages.
        /// </summary>
        public void ClearMessage()
        {
            Message = "";
        }

        #endregion Message

        #region Run Command

        /// <summary>
        /// Run the extract.
        /// </summary>
        public async void RunExtractAsync()
        {
            // Validate the parameters.
            if (!ValidateParameters())
                return;

			// Indicate the extract has not started.
			_dockPane.ExtractStatus = DockpaneMainViewModel.ExtractStatuses.NotStarted;

            // Clear any messages.
			ClearMessage();

            // Set the date variables.
            DateTime dateNow = DateTime.Now;
            _dateDD = dateNow.ToString("dd");
            _dateMM = dateNow.ToString("MM");
            _dateMMM = dateNow.ToString("MMM");
            _dateMMMM = dateNow.ToString("MMMM");
            _dateYY = dateNow.ToString("yy");
            _dateQtr = (Math.Ceiling(dateNow.Month / 3.0 + 2) % 4) + 1;
            _dateQQ = _dateQtr.ToString("00");
            _dateYYYY = dateNow.ToString("yyyy");
            _dateFFFF = StringFunctions.FinancialYear(dateNow);

            // Replace any date variables in the log file path.
            _logFilePath = _logFilePath.Replace("%dd%", _dateDD).Replace("%mm%", _dateMM).Replace("%mmm%", _dateMMM).Replace("%mmmm%", _dateMMMM);
            _logFilePath = _logFilePath.Replace("%yy%", _dateYY).Replace("%qq%", _dateQQ).Replace("%yyyy%", _dateYYYY).Replace("%ffff%", _dateFFFF);

            // Set the destination log file path.
            _logFile = _logFilePath + @"\DataExtractor_" + _userID + ".log";

            // Archive the log file (if it exists).
            if (ClearLogFile)
            {
                if (FileFunctions.FileExists(_logFile))
                {
                    // Get the last modified date/time for the current log file.
                    DateTime dateLogFile = File.GetLastWriteTime(_logFile);
                    string dateLastMod = dateLogFile.ToString("yyyy") + dateLogFile.ToString("MM") + dateLogFile.ToString("dd") + "_" +
                        dateLogFile.ToString("HH") + dateLogFile.ToString("mm") + dateLogFile.ToString("ss");

                    // Rename the current log file.
                    string logFileArchive = _logFilePath + @"\DataExtractor_" + _userID + "_" + dateLastMod + ".log";
                    if (!FileFunctions.RenameFile(_logFile, logFileArchive))
                    {
                        MessageBox.Show("Error: Cannot rename log file. Please make sure it is not open in another window.", _displayName, MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }
                }
            }

            // Create log file path.
            if (!FileFunctions.DirExists(_logFilePath))
            {
                try
                {
                    Directory.CreateDirectory(_logFilePath);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error: Cannot create directory " + _logFilePath + ". System error: " + ex.Message);
                    return;
                }
            }

            // Initialize the application-wide trace logging to redirect the output to the log file.
            InitializeTraceLogging(_logFile);

            // Set process status to blank to mimick process is running.
            _dockPane.ProcessStatus = "";

            // Update the fields and buttons in the form.
            UpdateFormControls();
            _dockPane.RefreshPanel1Buttons();

            string message;
            string image;

            try
            {
                // Process the extracts.
                bool success;
                try
                {
                    success = await ProcessExtractsAsync();
                }
                catch (Exception ex)
                {
                    success = false;
                    _extractErrors = true;
                    try { FileFunctions.WriteLine("Error: " + ex.Message); } catch { }
                }

                // Indicate that the extract process has completed (successfully or not).
                if (success)
                {
                    message = "Process complete!";
                    image = "Success";
                }
                else if (_extractErrors)
                {
                    message = "Process ended with errors!";
                    image = "Error";
                }
                else if (_dockPane.ExtractStatus == DockpaneMainViewModel.ExtractStatuses.Cancelled)
			    {
                    message = "Process cancelled!";
                    image = "Warning";
                }
                else
                {
                    message = "Process ended unexpectedly!";
                    image = "Error";
                }

			    // Indicate the extract is completing (only while cleanup is underway).
			    _dockPane.ExtractStatus = DockpaneMainViewModel.ExtractStatuses.Completing;
			}
			catch (Exception ex)
			{
				_extractErrors = true;
				message = "Process ended with errors!";
				image = "Error";
				try { FileFunctions.WriteLine("Error: " + ex.Message); } catch { }
			}

			try
			{
				// Finish up now the extract has stopped (successfully or not).
				StopExtract(message, image);
			}
			catch (Exception ex)
			{
				try { FileFunctions.WriteLine("Error finishing extract: " + ex.Message); } catch { }
			}
			finally
			{
				// Always restore the idle state and refresh both tabs.
				_dockPane.ExtractStatus = DockpaneMainViewModel.ExtractStatuses.NotStarted;
				_dockPane.ProgressUpdate(null, -1, -1);
				UpdateFormControls();
				_dockPane.RefreshPanel1Buttons();
			}
		}

        /// <summary>
        /// Validate the form parameters.
        /// </summary>
        /// <returns>True if parameters are valid, false otherwise.</returns>
        private bool ValidateParameters()
        {
            // At least one partner must be selected,
            if (!PartnersList.Where(p => p.IsSelected).Any())
            {
                ShowMessage("Please select at least one partner to extract.", MessageType.Warning);
                return false;
            }

            // At least one GIS Map layer or SQL table must be selected,
            if (!MapLayersList.Where(p => p.IsSelected).Any() && !SQLLayersList.Where(s => s.IsSelected).Any())
            {
                ShowMessage("Please select at least one map or SQL table to extract.", MessageType.Warning);
                return false;
            }

            // A selection type must be selected.
            if (string.IsNullOrEmpty(SelectionType))
            {
                ShowMessage("Please select the type of selection required.", MessageType.Warning);
                return false;
            }

            ClearMessage();
            return true;
        }

        #endregion Run Command

        #region Properties

        /// <summary>
        /// The list of active partners.
        /// </summary>
        private ObservableCollection<Partner> _partnersList;

        private ObservableCollection<Partner> _activePartnersList;

        /// <summary>
        /// Get/Set the list of active partners.
        /// </summary>
        public ObservableCollection<Partner> PartnersList
        {
            get
            {
                return _partnersList;
            }
            set
            {
                _partnersList = value;
                OnPropertyChanged(nameof(PartnersListExpandButtonVisibility));
            }
        }

        private double _partnersListHeight = Double.NaN;

        /// <summary>
        /// Get the height of the partners list.
        /// </summary>
        public double PartnersListHeight
        {
            get
            {
                if (_activePartnersList == null || _activePartnersList.Count == 0)
                    return 55;
                else
                    return _partnersListHeight;
            }
        }

        /// <summary>
        /// Get the content of the partners list expand button.
        /// </summary>
        public string PartnersListExpandButtonContent
        {
            get
            {
                if (!Double.IsFinite(_partnersListHeight))
                    return "-";
                else
                    return "+";
            }
        }

        /// <summary>
        /// Triggered when the selection in the list of Partners changes.
        /// </summary>
        public int PartnersList_SelectedIndex
        {
            set
            {
                // Check if the run button is now enabled/disabled.
                _dockPane.CheckRunButton();
            }
        }

        private List<Partner> _selectedPartners;

        /// <summary>
        /// Get/Set the selected SQL tables.
        /// </summary>
        public List<Partner> SelectedPartners
        {
            get
            {
                return _selectedPartners;
            }
            set
            {
                _selectedPartners = value;
            }
        }

        /// <summary>
        /// The list of SQL tables.
        /// </summary>
        private ObservableCollection<SQLLayer> _sqlLayersList;

        /// <summary>
        /// Get the list of SQL tables.
        /// </summary>
        public ObservableCollection<SQLLayer> SQLLayersList
        {
            get
            {
                return _sqlLayersList;
            }
            set
            {
                _sqlLayersList = value;
                OnPropertyChanged(nameof(SQLLayersListExpandButtonVisibility));
            }
        }

        private double _sqlLayersListHeight = Double.NaN;

        /// <summary>
        /// Get the height of the SQL layers list.
        /// </summary>
        public double SQLLayersListHeight
        {
            get
            {
                if (_sqlLayersList == null || _sqlLayersList.Count == 0)
                    return 55;
                else
                    return _sqlLayersListHeight;
            }
        }

        /// <summary>
        /// Get the content of the SQL layers list expand button.
        /// </summary>
        public string SQLLayersListExpandButtonContent
        {
            get
            {
                if (!Double.IsFinite(_sqlLayersListHeight))
                    return "-";
                else
                    return "+";
            }
        }

        /// <summary>
        /// Triggered when the selection in the list of SQL tables changes.
        /// </summary>
        public int SQLLayersList_SelectedIndex
        {
            set
            {
                // Check if the run button is now enabled/disabled.
                _dockPane.CheckRunButton();
            }
        }

        private List<SQLLayer> _selectedSQLLayers;

        /// <summary>
        /// Get/Set the selected SQL tables.
        /// </summary>
        public List<SQLLayer> SelectedSQLLayers
        {
            get
            {
                return _selectedSQLLayers;
            }
            set
            {
                _selectedSQLLayers = value;
            }
        }

        /// <summary>
        /// The list of loaded GIS Map layers.
        /// </summary>
        private ObservableCollection<MapLayer> _mapLayersList;

        /// <summary>
        /// Get the list of loaded GIS Map layers.
        /// </summary>
        public ObservableCollection<MapLayer> MapLayersList
        {
            get
            {
                return _mapLayersList;
            }
            set
            {
                _mapLayersList = value;
                OnPropertyChanged(nameof(MapLayersListExpandButtonVisibility));
            }
        }

        private double _mapLayersListHeight = Double.NaN;

        /// <summary>
        /// Get the height of the map layers list.
        /// </summary>
        public double MapLayersListHeight
        {
            get
            {
                if (_mapLayersList == null || _mapLayersList.Count == 0)
                    return 55;
                else
                    return _mapLayersListHeight;
            }
        }

        /// <summary>
        /// Get the content of the map layers list expand button.
        /// </summary>
        public string MapLayersListExpandButtonContent
        {
            get
            {
                if (!Double.IsFinite(_mapLayersListHeight))
                    return "-";
                else
                    return "+";
            }
        }

        /// <summary>
        /// Triggered when the selection in the list of GIS Map layers changes.
        /// </summary>
        public int MapLayersList_SelectedIndex
        {
            set
            {
                // Check if the run button is now enabled/disabled.
                _dockPane.CheckRunButton();
            }
        }

        private List<MapLayer> _selectedMapLayers;

        /// <summary>
        /// Get/Set the selected GIS Map layers.
        /// </summary>
        public List<MapLayer> SelectedMapLayers
        {
            get
            {
                return _selectedMapLayers;
            }
            set
            {
                _selectedMapLayers = value;
            }
        }

        private List<string> _selectionTypeList;

        /// <summary>
        /// Get/Set the options for whether the output layers will be added
        /// to the map.
        /// </summary>
        public List<string> SelectionTypeList
        {
            get
            {
                return _selectionTypeList;
            }
            set
            {
                _selectionTypeList = value;

                // Update the fields and buttons in the form.
                OnPropertyChanged(nameof(SelectionTypeListEnabled));
            }
        }

        private string _selectionType;

        /// <summary>
        /// Get/Set the selection type.
        /// </summary>
        public string SelectionType
        {
            get
            {
                return _selectionType;
            }
            set
            {
                _selectionType = value;

                // Check if the run button is now enabled/disabled.
                _dockPane.CheckRunButton();
            }
        }

        private bool _applyExclusionClause;

        /// <summary>
        /// Get/Set if the exclusion clause should be applied.
        /// </summary>
        public bool ApplyExclusionClause
        {
            get
            {
                return _applyExclusionClause;
            }
            set
            {
                _applyExclusionClause = value;
            }
        }

        private bool _useCentroids;

        /// <summary>
        /// Get/Set if centroids should be used for the spatial selection.
        /// </summary>
        public bool UseCentroids
        {
            get
            {
                return _useCentroids;
            }
            set
            {
                _useCentroids = value;
            }
        }

        private bool _uploadToServer;

        /// <summary>
        /// Get/Set if the partner layer should be uploaded to the server.
        /// </summary>
        public bool UploadToServer
        {
            get
            {
                return _uploadToServer;
            }
            set
            {
                _uploadToServer = value;
            }
        }

        private string _partnerClause;

        /// <summary>
        /// Get/Set the where clause used to identify active partners.
        /// </summary>
        public string PartnerClause
        {
            get
            {
                return _partnerClause;
            }
            set
            {
                _partnerClause = value;
            }
        }

        private bool _clearLogFile;

        /// <summary>
        /// Is the log file to be cleared before running the extract?
        /// </summary>
        public bool ClearLogFile
        {
            get
            {
                return _clearLogFile;
            }
            set
            {
                _clearLogFile = value;
            }
        }

        private bool _openLogFile;

        /// <summary>
        /// Is the log file to be opened after running the extract?
        /// </summary>
        public bool OpenLogFile
        {
            get
            {
                return _openLogFile;
            }
            set
            {
                _openLogFile = value;
            }
        }

        private bool _pauseMap;

        /// <summary>
        /// Whether the map processing should be paused during processing?
        /// </summary>
        public bool PauseMap
        {
            get
            {
                return _pauseMap;
            }
            set
            {
                _pauseMap = value;
            }
        }

        #endregion Properties

        #region Debug Logging

        /// <summary>
        /// Initializes trace logging by redirecting Trace output to a log file.
        /// This method ensures the log file is opened in append mode with proper flushing
        /// and listener setup for reliable logging output.
        /// </summary>
        /// <param name="logFilePath">The full path to the log file.</param>
        private static void InitializeTraceLogging(string logFilePath)
        {
            // Close any existing listeners before setting up a new one.
            CloseTraceLogging();

            // Open the log file stream in append mode, allowing concurrent read/write access.
            var logFileStream = new FileStream(
                logFilePath,
                FileMode.Append,      // Ensure new logs are added to the end of the file.
                FileAccess.Write,     // Only write access is needed.
                FileShare.ReadWrite); // Allow other processes to read or write concurrently.

            // Wrap the file stream with a StreamWriter for better buffering and encoding control.
            var writer = new StreamWriter(logFileStream)
            {
                AutoFlush = true // Ensure log messages are written immediately without buffering delay.
            };

            // Create a trace listener that writes to the StreamWriter.
            var listener = new FilteredTraceListener(writer)
            {
                // Include timestamp in trace output.
                TraceOutputOptions = TraceOptions.DateTime
            };

            // Enable automatic flushing of the Trace buffer after each write.
            Trace.AutoFlush = true;

            // Add our configured listener to the Trace system.
            Trace.Listeners.Add(listener);
        }

        /// <summary>
        /// Closes and removes all FilteredTraceListener instances from the Trace listeners collection, ensuring that
        /// any buffered trace output is flushed and resources are released.
        /// </summary>
        /// <remarks>This method only affects listeners of type FilteredTraceListener and does not remove
        /// or modify other trace listeners. It should be called when trace logging is no longer needed to release file
        /// handles and other resources associated with custom trace listeners.</remarks>
        private static void CloseTraceLogging()
        {
            // Only remove our own listeners; don't clobber ArcGIS Pro / other add-ins.
            for (int i = Trace.Listeners.Count - 1; i >= 0; i--)
            {
                if (Trace.Listeners[i] is FilteredTraceListener listener)
                {
                    listener.Flush(); // Ensure all buffered output is written to the underlying stream.
                    listener.Close(); // Release the file handle and resources used by the listener.
                    Trace.Listeners.RemoveAt(i);
                }
            }
        }

        #endregion Debug Logging

        #region Methods

        /// <summary>
        /// Gets the add-in version as declared in config.daml.
        /// </summary>
        /// <returns>The add-in version, or "Unknown" if it cannot be resolved.</returns>
        public static string GetAddInVersion()
        {
            var addInInfo = FrameworkApplication
                .GetAddInInfos()
                .FirstOrDefault(ai =>
                    ai != null &&
                    string.Equals(ai.ID, _addInId, StringComparison.OrdinalIgnoreCase));

            return addInInfo?.Version ?? "Unknown";
        }

        /// <summary>
        /// Update the fields and buttons in the form.
        /// </summary>
        private void UpdateFormControls()
        {
            UpdateFormFields();

            // Check if the run button is now enabled/disabled.
            _dockPane.CheckRunButton();
        }

        /// <summary>
        /// Update the fields in the form.
        /// </summary>
        private void UpdateFormFields()
        {
            OnPropertyChanged(nameof(PartnersList));
            OnPropertyChanged(nameof(PartnersListEnabled));
            OnPropertyChanged(nameof(SQLLayersList));
            OnPropertyChanged(nameof(SQLLayersListEnabled));
            OnPropertyChanged(nameof(MapLayersList));
            OnPropertyChanged(nameof(MapLayersListEnabled));
            OnPropertyChanged(nameof(SelectionTypeList));
            OnPropertyChanged(nameof(SelectionTypeListEnabled));
            OnPropertyChanged(nameof(OptionsEnabled));
            OnPropertyChanged(nameof(Message));
            OnPropertyChanged(nameof(HasMessage));
        }

        public async Task<bool> EstablishSDEConnectionAsync(bool message)
        {
            // Get the SDE file properties.
            string sdeFilePath = _toolConfig.SDEFilePath;
            string sdeFileName = _toolConfig.SDEFileName;
            string dbInstance = _toolConfig.DbInstance;
            string dbName = _toolConfig.DbName;

            // Replace any illegal characters.
            string userID = StringFunctions.StripIllegals(Environment.UserName, "_", false);
            string serverName = StringFunctions.StripIllegals(dbInstance, "_", false);
            string databaseName = StringFunctions.StripIllegals(dbName, "_", false);

            // Replace hyphens with underscore.
            userID = userID.Replace('-', '_');
            serverName = serverName.Replace('-', '_');
            databaseName = databaseName.Replace('-', '_');

            // User ID should be something at least.
            _userID = userID;
            if (string.IsNullOrEmpty(_userID))
                _userID = "Temp";

            // Set the SDE file name.
            _sdeFile = sdeFilePath + @"\" + sdeFileName;

            // If the SDE file name is not found then exit.
            if ((!string.IsNullOrWhiteSpace(sdeFileName)) && (!FileFunctions.FileExists(sdeFilePath + @"\" + sdeFileName)))
            {
                if (message)
                    MessageBox.Show("SDE connection file '" + _sdeFile + "' not found.", "DataExtractor", MessageBoxButton.OK, MessageBoxImage.Error);

                return false;
            }

            // If the SDE file name is not set then set the name.
            if (string.IsNullOrWhiteSpace(sdeFileName))
            {
                sdeFileName = serverName + "_" + databaseName + "_" + _userID + ".sde";
                _sdeFile = sdeFilePath + @"\" + sdeFileName;

                // No need to change the target schema to the userid as ArcGIS Pro
                // will set the the target schema based on the SDE file anyway.
                //_targetSchema = _userID;
            }

            _dockPane.FormLoading = true;
            _dockPane.ProgressUpdate("Establishing connection...");

            // Check if the SDE file exists.
            bool sdeFileExists = FileFunctions.FileExists(_sdeFile);
            if (!sdeFileExists)
            {
                // Create the SDE file.
                if (await SQLServerFunctions.CreateSDEConnectionAsync(sdeFilePath, sdeFileName, dbInstance, dbName))
                {
                    sdeFileExists = true;
                }
                else
                {
                    if (message)
                        MessageBox.Show("SDE connection file '" + _sdeFile + "' not created.", "DataExtractor", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }

            // Check the connection works.
            bool sdeFileValid = false;
            if (sdeFileExists)
            {
                try
                {
                    if (await SQLServerFunctions.CheckSDEConnectionAsync(_sdeFile))
                    {
                        sdeFileValid = true;
                    }
                    else
                    {
                        if (message)
                            MessageBox.Show("SDE connection file '" + _sdeFile + "' not valid.", "DataExtractor", MessageBoxButton.OK, MessageBoxImage.Error);
                    }
                }
                catch (Exception)
                {
                    if (message)
                        MessageBox.Show("SDE connection file '" + _sdeFile + "' not valid.", "DataExtractor", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }

            // Hide progress update.
            _dockPane.ProgressUpdate(null, -1, -1);

            // Indicate the connection has been established.
            _dockPane.FormLoading = false;

            // Force UI update
            //await Task.Delay(1);
            await Application.Current.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.Background);

            if (!sdeFileValid)
                return false;

            // Create a new SQL functions object.
            string dbConnectionString = _toolConfig.DbConnectionString;
            int dbTimeoutSeconds = _toolConfig.DbTimeoutSeconds;
            _sqlFunctions = new(_sdeFile, dbConnectionString, dbTimeoutSeconds);

            return true;
        }

        /// <summary>
        /// Set all of the form fields to their default values.
        /// </summary>
        /// <param name="reset"></param>
        /// <returns>The task performing the asynchronous operation.</returns>
        public async Task ResetFormAsync(bool reset)
        {
            // Clear the partner selections first (to avoid selections being retained).
            if (_partnersList != null)
            {
                foreach (Partner layer in _partnersList)
                {
                    layer.IsSelected = false;
                }
            }

            // Clear the SQL table selections first (to avoid selections being retained).
            if (_sqlLayersList != null)
            {
                foreach (SQLLayer layer in _sqlLayersList)
                {
                    layer.IsSelected = false;
                }
            }

            // Clear the map layer selections first (to avoid selections being retained).
            if (_mapLayersList != null)
            {
                foreach (MapLayer layer in _mapLayersList)
                {
                    layer.IsSelected = false;
                }
            }

            // Default selection type.
            if (_toolConfig.DefaultSelectType > 0)
                SelectionType = _toolConfig.SelectTypeOptions[_toolConfig.DefaultSelectType - 1];

            // Default apply exclusion clause.
            if (_toolConfig.DefaultApplyExclusionClause == true)
                ApplyExclusionClause = (bool)_toolConfig.DefaultApplyExclusionClause;

            // Default use centroids.
            if (_toolConfig.DefaultUseCentroids == true)
                UseCentroids = (bool)_toolConfig.DefaultUseCentroids;

            // Default upload to server.
            if (_toolConfig.DefaultUploadToServer == true)
                UploadToServer = (bool)_toolConfig.DefaultUploadToServer;

            // Log file.
            ClearLogFile = _toolConfig.DefaultClearLogFile;
            OpenLogFile = _toolConfig.DefaultOpenLogFile;

            // Pause map.
            PauseMap = _toolConfig.PauseMap;

            // Reload the list of partners, SQL tables, and open GIS map layers.
            await LoadListsAsync(reset, true);
        }

        /// <summary>
        /// Load the list of partners, SQL tables, and open GIS map layers.
        /// </summary>
        /// <param name="reset"></param>
        /// <param name="message"></param>
        /// <returns>The task performing the asynchronous operation.</returns>
        public async Task LoadListsAsync(bool reset, bool message)
        {
            // If already processing then exit.
            if (_dockPane.ProcessStatus != null)
                return;

            // Expand the lists (ready to be resized later).
            _partnersListHeight = Double.NaN;
            _sqlLayersListHeight = Double.NaN;
            _mapLayersListHeight = Double.NaN;

            _dockPane.FormLoading = true;
            if (reset)
                _dockPane.ProgressUpdate("Refreshing lists...");
            else
                _dockPane.ProgressUpdate("Loading lists...");

            // Force UI update
            //await Task.Delay(1);
            await Application.Current.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.Background);

            // Clear any messages.
            ClearMessage();

            // Update the fields and buttons in the form.
            UpdateFormControls();

            // Get the list of SQL table names from SQL Server (don't wait).
            Task sqlTableNamesTask = GetSQLTableNamesAsync();

            // Load the list of partners (don't wait)
            Task<string> partnersTask = LoadPartnersAsync();

            // Reload the list of SQL layers from the XML profile (don't wait).
            Task<string> sqlLayersTask = LoadSQLLayersAsync();

            // Reload the list of GIS map layers (don't wait).
            Task<string> mapLayersTask = LoadMapLayersAsync();

            // Wait for all of the lists to load.
            await Task.WhenAll(partnersTask, sqlTableNamesTask, sqlLayersTask, mapLayersTask);

            // Set the list of active partners (in partner name order).
            PartnersList = new ObservableCollection<Partner>(_activePartnersList.OrderBy(a => a.PartnerName));

            // Set the list of SQL tables.
            SQLLayersList = new ObservableCollection<SQLLayer>(_sqlXMLLayersList);

            // Set the list of open layers.
            MapLayersList = new ObservableCollection<MapLayer>(_openMapLayersList);

            // Hide progress update.
            _dockPane.ProgressUpdate(null, -1, -1);

            // Indicate the load has finished.
            _dockPane.FormLoading = false;

            // Update the fields and buttons in the form.
            UpdateFormControls();
            _dockPane.RefreshPanel1Buttons();

            // Force list heights to reset.
            PartnersListExpandCommandClick(null);
            SQLLayersListExpandCommandClick(null);
            MapLayersListExpandCommandClick(null);

            // Show any message from loading the partner list.
            if (partnersTask.Result != null!)
            {
                ShowMessage(partnersTask.Result, MessageType.Warning);
                if (message)
                    MessageBox.Show(partnersTask.Result, _displayName, MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            // Inform the user no tables found in SQL Server.
            if (_sqlFunctions.TableNames.Count == 0)
            {
                ShowMessage("No tables found in SQL Server", MessageType.Warning);
                return;
            }

            // Inform the user no filtered tables found.
            if (_sqlTableNames.Count == 0)
            {
                ShowMessage("No tables found matching wildcard criteria", MessageType.Warning);
                return;
            }

            // Show any message from loading the SQL layers list.
            if (sqlLayersTask.Result != null!)
            {
                ShowMessage(sqlLayersTask.Result, MessageType.Warning);
                if (message)
                    MessageBox.Show(sqlLayersTask.Result, _displayName, MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            // Show any message from loading the map layers list.
            if (mapLayersTask.Result != null!)
            {
                ShowMessage(mapLayersTask.Result, MessageType.Warning);
                if (message)
                    MessageBox.Show(mapLayersTask.Result, _displayName, MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }
        }

        /// <summary>
        /// Load the list of active partners.
        /// </summary>
        /// <returns>The task returns an error message, or null if successful.</returns>
        public async Task<string> LoadPartnersAsync()
        {
            if (_mapFunctions == null || _mapFunctions.MapName == null || MapView.Active.Map.Name != _mapFunctions.MapName)
            {
                // Create a new map functions object.
                _mapFunctions = new();
            }

            // Check if there is an active map.
            bool mapOpen = _mapFunctions.MapName != null;

            // Reset the list of active partners.
            _activePartnersList = [];

            if (!mapOpen)
                return null;

            // Check the partner table is loaded.
            if (await _mapFunctions.FindLayerAsync(_partnerTable) == null)
                return "Partner table '" + _partnerTable + "' not found.";

            // Check all of the partner columns are in the partner table.
            List<string> allPartnerColumns = _toolConfig.AllPartnerColumns;

            // Get the list of partner columns that exist in the partner table.
            List<string> existingPartnerColumns = await _mapFunctions.GetExistingFieldsAsync(_partnerTable, allPartnerColumns);

            // Report on the fields that aren't found.
            var missingPartnerColumns = allPartnerColumns.Except(existingPartnerColumns).ToList();
            if (missingPartnerColumns.Count != 0)
            {
                string errMessage = "";
                foreach (string columnName in missingPartnerColumns)
                {
                    errMessage = errMessage + "'" + columnName + "', ";
                }
                return string.Format("The column(s) {0} could not be found in table '{1}'.", errMessage.Substring(0, errMessage.Length - 2), _partnerTable);
            }

            // Set the default partner where clause
            _partnerClause = _toolConfig.PartnerClause;
            if (string.IsNullOrEmpty(_partnerClause))
                _partnerClause = _toolConfig.ActiveColumn + " = 'Y'";

            // Get the list of active partners from the partner layer.
            _partners = await _mapFunctions.GetActiveParnersAsync(_partnerTable, _partnerClause, _partnerColumn, _shortColumn, _notesColumn,
                _formatColumn, _exportColumn, _sqlTableColumn, _sqlFilesColumn, _mapFilesColumn, _tagsColumn, _activeColumn);

            // Show a message if there are no active partners.
            if (_partners == null || _partners.Count == 0)
                return string.Format("No active partners found in table '{0}'", _partnerTable);

            // Loop through all of the active partners and add them
            // to the list.
            foreach (Partner partner in _partners)
            {
                // Add the active partners to the list.
                _activePartnersList.Add(partner);
            }

            return null;
        }

        /// <summary>
        /// Load the list of SQL layers.
        /// </summary>
        /// <returns>The task returns an error message, or null if successful.</returns>
        public async Task<string> LoadSQLLayersAsync()
        {
            // Reset the list of SQL tables.
            _sqlXMLLayersList = [];

            // Load the SQL table variables from the XML profile.
            bool sqlLayersloaded = false;
            try
            {
                await Task.Run(() =>
                {
                    if (_toolConfig.GetSQLVariables())
                        sqlLayersloaded = true;
                });
            }
            catch (Exception ex)
            {
                // Only report message if user was prompted for the XML
                // file (i.e. the user interface has already loaded).
                return "Error loading XML file. " + ex.Message;
            }

            if (!sqlLayersloaded)
                return "Error loading SQL variables from XML file.";

            // Get all of the SQL table details.
            _sqlLayers = _toolConfig.SQLLayers;

            await Task.Run(() =>
            {
                // Loop through all of the layers to check if they are open
                // in the active map.
                foreach (SQLLayer table in _sqlLayers)
                {
                    // Add the open layers to the list.
                    _sqlXMLLayersList.Add(table);
                }
            });

            return null;
        }

        /// <summary>
        /// Load the list of open GIS layers.
        /// </summary>
        /// <returns>The task returns an error message, or null if successful.</returns>
        public async Task<string> LoadMapLayersAsync()
        {
            // Reset the list of open layers.
            _openMapLayersList = [];

            // Reset the list of closed layers.
            _closedMapLayersList = [];

            // Load the map layer variables from the XML profile.
            bool mapLayersloaded = false;
            try
            {
                await Task.Run(() =>
                {
                    if (_toolConfig.GetMapVariables())
                        mapLayersloaded = true;
                });
            }
            catch (Exception ex)
            {
                // Only report message if user was prompted for the XML
                // file (i.e. the user interface has already loaded).
                return "Error loading XML file. " + ex.Message;
            }

            if (!mapLayersloaded)
                return "Error loading Map variables from XML file.";

            // Get all of the map layer details.
            _mapLayers = _toolConfig.MapLayers;

            await Task.Run(async() =>
            {
                if (_mapFunctions == null || _mapFunctions.MapName == null || MapView.Active is null || MapView.Active.Map.Name != _mapFunctions.MapName)
                {
                    // Create a new map functions object.
                    _mapFunctions = new();
                }

                // Check if there is an active map.
                bool mapOpen = _mapFunctions.MapName != null;

                if (mapOpen)
                {
                    List<MapLayer> allLayers = _mapLayers;

                    // Loop through all of the layers to check if they are open
                    // in the active map.
                    foreach (MapLayer layer in allLayers)
                    {
                        if (await _mapFunctions.FindLayerAsync(layer.LayerName) != null)
                        {
                            // Add the open layers to the list.
                            _openMapLayersList.Add(layer);
                        }
                        else
                        {
                            // Only add if the user wants to be warned of this one.
                            if (layer.LoadWarning)
                                _closedMapLayersList.Add(layer.LayerName);
                        }
                    }
                }
            });

            // Show a message if there are no open map layers.
            if (_openMapLayersList.Count == 0)
                return "No map layers in active map.";

            // Warn the user of any closed map layers.
            int closedLayerCount = _closedMapLayersList.Count;
            if (closedLayerCount > 0)
            {
                string closedLayerWarning = "";
                if (closedLayerCount == 1)
                {
                    closedLayerWarning = "Map layer '" + _closedMapLayersList[0] + "' is not loaded.";
                }
                else
                {
                    closedLayerWarning = string.Format("{0} map layers are not loaded.", closedLayerCount.ToString());
                }

                return closedLayerWarning;
            }

            return null;
        }

        /// <summary>
        /// Clear the list of partners, SQL tables, and open GIS map layers.
        /// </summary>
        public void ClearFormLists()
        {
            // If not already processing.
            if (_dockPane.ProcessStatus == null)
            {
                // Clear the list of partners.
                PartnersList = [];

                // Clear the list of SQL tables.
                SQLLayersList = [];

                // Clear the list of open GIS map layers.
                MapLayersList = [];

                // Update the fields and buttons in the form.
                UpdateFormControls();
            }
        }

        /// <summary>
        /// Validate and run the extract.
        /// </summary>
        /// <returns>The task returns true if successful, false otherwise.</returns>
        private async Task<bool> ProcessExtractsAsync()
        {
            if (_mapFunctions == null || _mapFunctions.MapName == null)
            {
                // Create a new map functions object.
                _mapFunctions = new();
            }

            // Reset extract errors flag.
            _extractErrors = false;

            // Selected list items.
            _selectedPartners = [.. PartnersList.Where(p => p.IsSelected)];
            _selectedSQLLayers = [.. SQLLayersList.Where(s => s.IsSelected)];
            _selectedMapLayers = [.. MapLayersList.Where(m => m.IsSelected)];

            // What is the selection type?
            SelectionTypeOptions selectionTypeOption = SelectionTypeOptions.SpatialOnly;
            int selectionTypeNum = 0;
            if (_defaultSelectType > 0)
            {
                if (SelectionType.Equals("spatial only", StringComparison.OrdinalIgnoreCase))
                {
                    selectionTypeOption = SelectionTypeOptions.SpatialOnly;
                    selectionTypeNum = 1;
                }
                else if (SelectionType.Equals("survey tags only", StringComparison.OrdinalIgnoreCase))
                {
                    selectionTypeOption = SelectionTypeOptions.TagsOnly;
                    selectionTypeNum = 2;
                }
                else if (SelectionType.Equals("spatial and survey tags", StringComparison.OrdinalIgnoreCase))
                {
                    selectionTypeOption = SelectionTypeOptions.SpatialAndTags;
                    selectionTypeNum = 3;
                }
            }

            // Will the exclusion clause be applied?
            bool applyExclusionClause = ApplyExclusionClause;

            // Will centroids be user for the selection?
            bool useCentroids = UseCentroids;

            // Will the partner table be uploaded to SQL server first?
            bool uploadToServer = UploadToServer;

            // Replace any date variables in the default path.
            string defaultPath = _defaultPath.Replace("%dd%", _dateDD).Replace("%mm%", _dateMM).Replace("%mmm%", _dateMMM).Replace("%mmmm%", _dateMMMM);
            defaultPath = defaultPath.Replace("%yy%", _dateYY).Replace("%qq%", _dateQQ).Replace("%yyyy%", _dateYYYY).Replace("%ffff%", _dateFFFF);

            // Replace any date variables in the partner folder.
            string partnerFolder = _partnerFolder.Replace("%dd%", _dateDD).Replace("%mm%", _dateMM).Replace("%mmm%", _dateMMM).Replace("%mmmm%", _dateMMMM);
            partnerFolder = partnerFolder.Replace("%yy%", _dateYY).Replace("%qq%", _dateQQ).Replace("%yyyy%", _dateYYYY).Replace("%ffff%", _dateFFFF);

            // Replace any date variables in the GDB name.
            string gdbName = _gdbName.Replace("%dd%", _dateDD).Replace("%mm%", _dateMM).Replace("%mmm%", _dateMMM).Replace("%mmmm%", _dateMMMM);
            gdbName = gdbName.Replace("%yy%", _dateYY).Replace("%qq%", _dateQQ).Replace("%yyyy%", _dateYYYY).Replace("%ffff%", _dateFFFF);

            // Trim any trailing spaces (directory functions don't deal with them well).
            partnerFolder = partnerFolder.Trim();
            gdbName = gdbName.Trim();
            string arcGISFolder = _arcGISFolder.Trim();
            string csvFolder = _csvFolder.Trim();
            string txtFolder = _txtFolder.Trim();

            // Set a default GDB name if it's empty.
            if (string.IsNullOrEmpty(gdbName))
                gdbName = "Data";

            // Count the total number of steps to process.
            _extractCnt = 0;
            _extractTot = SelectedPartners.Count * (SelectedSQLLayers.Count + SelectedMapLayers.Count);

            // Stop if the user cancelled the process.
            if (_dockPane.ExtractStatus == DockpaneMainViewModel.ExtractStatuses.Cancelled)
				return false;

			// Indicate the extract is running.
			_dockPane.ExtractStatus = DockpaneMainViewModel.ExtractStatuses.Running;

			// Write the first line to the log file.
			FileFunctions.WriteLine("-----------------------------------------------------------------------");
            FileFunctions.WriteLine("Process started!");
            FileFunctions.WriteLine("-----------------------------------------------------------------------");

            // Log version info.
            FileFunctions.WriteLine("DataExtractor version: " + GetAddInVersion());
            FileFunctions.WriteLine("XML profile: " + _toolConfig.XMLFile);
            FileFunctions.WriteLine("Tool started by user: " + _userID);

            // If userid is temp.
            if (_userID == "Temp")
                FileFunctions.WriteLine("User ID not found. User ID used will be 'Temp'.");

            // Log the selected UI options.
            FileFunctions.WriteLine("");
            FileFunctions.WriteLine("Selected UI options:");
            FileFunctions.WriteLine("Upload partner table to server = '" + (uploadToServer ? "Yes" : "No") + "'");
            if (uploadToServer && _selectedSQLLayers.Count == 0)
                FileFunctions.WriteLine("Partner upload will be skipped because no SQL tables are selected");
            FileFunctions.WriteLine("Apply exclusion clause = '" + (applyExclusionClause ? "Yes" : "No") + "'");
            FileFunctions.WriteLine("Use centroids = '" + (useCentroids ? "Yes" : "No") + "'");
            FileFunctions.WriteLine("Selection type = '" + selectionTypeOption.ToString() + "' (" + selectionTypeNum + ")");

            FileFunctions.WriteLine("Partners selected = " + _selectedPartners.Count);
            FileFunctions.WriteLine("SQL extracts selected = " + _selectedSQLLayers.Count);
            FileFunctions.WriteLine("Map extracts selected = " + _selectedMapLayers.Count);
            FileFunctions.WriteLine("");

            // If exclusion clause is being applied.
            if (applyExclusionClause && !string.IsNullOrEmpty(_exclusionClause))
                FileFunctions.WriteLine("Applying exclusion clause ... " + _exclusionClause);
            else
                FileFunctions.WriteLine("No exclusion clause will be applied");

            // Clear the partner features selection.
            await _mapFunctions.ClearLayerSelectionAsync(_partnerTable);

            // If at least one SQL table is selected).
            if (_selectedSQLLayers.Count > 0)
            {
                if (useCentroids)
                    FileFunctions.WriteLine("Selecting features using centroids ...");
                else
                    FileFunctions.WriteLine("Selecting features using boundaries ...");

                FileFunctions.WriteLine("Performing selection type '" + selectionTypeOption.ToString() + "' ...");

                // Upload the partner table if required.
                if (uploadToServer)
                {
                    _dockPane.ProgressUpdate("Uploading table to server", -1, -1);

                    FileFunctions.WriteLine("Uploading partner table to server ...");

                    // Get the full layer path (in case it's nested in one or more groups).
                    string partnerLayerPath = await _mapFunctions.GetLayerPathAsync(_partnerTable);

                    if (!await ArcGISFunctions.CopyFeaturesAsync(partnerLayerPath, _sdeFile + @"\" + _targetSchema + "." + _partnerTable, false))
                    {
                        FileFunctions.WriteLine("Error: Uploading partner table.");
                        _extractErrors = true;
                        return false;
                    }

                    FileFunctions.WriteLine("Upload to server complete.");
                }
            }

            // Pause the map redrawing.
            if (PauseMap)
                _mapFunctions.PauseDrawing(true);

            // Loop through the selected partners, processing each one.
            foreach (Partner selectedPartner in SelectedPartners)
            {
                // Stop if the user cancelled the process.
                if (_dockPane.ExtractStatus == DockpaneMainViewModel.ExtractStatuses.Cancelled)
                    break;

                // Get the partner name and abbreviation.
                string partnerName = selectedPartner.PartnerName;
                string partnerAbbr = selectedPartner.ShortName;

                FileFunctions.WriteLine("");
                FileFunctions.WriteLine("-----------------------------------------------------------------------");
                FileFunctions.WriteLine("Processing partner '" + partnerName + "' (" + partnerAbbr + ") ...");
                FileFunctions.WriteLine("");

                // Process the selected partner.
                if (!await ProcessPartnerAsync(selectedPartner, selectionTypeNum, applyExclusionClause, useCentroids, defaultPath, partnerFolder, gdbName, arcGISFolder, csvFolder, txtFolder))
                    _extractErrors = true;

                // Log the completion of this partner.
                FileFunctions.WriteLine("Processing for partner complete.");
                FileFunctions.WriteLine("-----------------------------------------------------------------------");
            }

            // Increment the progress value to the last step.
            _dockPane.ProgressUpdate("Cleaning up...", _extractCnt, 0);

            // Clean up after the extract.
            await CleanUpExtractAsync();

            // If there were errors or the process was cancelled then exit.
            if ((_extractErrors) || (_dockPane.ExtractStatus == DockpaneMainViewModel.ExtractStatuses.Cancelled))
                return false;

            return true;
        }

        /// <summary>
        /// Indicate that the extract process has stopped (either
        /// successfully or otherwise).
        /// </summary>
        /// <param name="message"></param>
        /// <param name="image"></param>
        private void StopExtract(string message, string image)
        {
            FileFunctions.WriteLine("-----------------------------------------------------------------------");
            FileFunctions.WriteLine(message);
            FileFunctions.WriteLine("-----------------------------------------------------------------------");

			try
			{
				// Resume the map redrawing.
				_mapFunctions.PauseDrawing(false);
			}
			catch { }

			try
			{
				string imageSource = string.Format("pack://application:,,,/DataExtractor;component/Images/{0}32.png", image);

				// Notify user of completion.
				Notification notification = new()
				{
					Title = _displayName,
					Severity = Notification.SeverityLevel.High,
					Message = message,
					ImageSource = new BitmapImage(new Uri(imageSource)) as ImageSource
				};
				FrameworkApplication.AddNotification(notification);
			}
			catch { }

			try
			{
				// Flushes and closes all trace listeners.
				CloseTraceLogging();
			}
			catch { }

			try
			{
				// Open the log file (if required).
				if (OpenLogFile || _extractErrors)
					Process.Start(new ProcessStartInfo("notepad.exe", _logFile) { UseShellExecute = true });
			}
			catch { }
		}

        /// <summary>
        /// Clean up after the extract has completed (successfully or not).
        /// </summary>
        /// <returns>The task performing the asynchronous operation.</returns>
        private async Task CleanUpExtractAsync()
        {
            FileFunctions.WriteLine("");

            // Clear the partner features selection.
            await _mapFunctions.ClearLayerSelectionAsync(_partnerTable);
        }

        /// <summary>
        /// Process the selected partner to extract any required SQL and map layers.
        /// </summary>
        /// <param name="partner"></param>
        /// <param name="selectionTypeNum"></param>
        /// <param name="applyExclusionClause"></param>
        /// <param name="useCentroids"></param>
        /// <param name="defaultPath"></param>
        /// <param name="partnerFolder"></param>
        /// <param name="gdbName"></param>
        /// <param name="arcGISFolder"></param>
        /// <param name="csvFolder"></param>
        /// <param name="txtFolder"></param>
        /// <returns>The task returns true if successful, false otherwise.</returns>
        private async Task<bool> ProcessPartnerAsync(Partner partner, int selectionTypeNum, bool applyExclusionClause, bool useCentroids,
            string defaultPath, string partnerFolder, string gdbName, string arcGISFolder, string csvFolder, string txtFolder)
        {
            // Get the partner details.
            string partnerName = partner.PartnerName;
            string partnerAbbr = partner.ShortName;
            string sqlTable = partner.SQLTable;

            _dockPane.ProgressUpdate("Processing '" + partnerName + "'...", _extractCnt, _extractTot);

            // Select the correct partner polygon.
            string filterClause = _partnerColumn + " = '" + partnerName + "' AND (" + _partnerClause + ")";
            if (!await _mapFunctions.SelectLayerByAttributesAsync(_partnerTable, filterClause, SelectionCombinationMethod.New))
            {
                FileFunctions.WriteLine("Error: Selecting partner boundary.");
                return false;
            }

            // Get the partner table feature layer.
            FeatureLayer partnerLayer = await _mapFunctions.FindLayerAsync(_partnerTable);
            if (partnerLayer == null)
                return false;

            // Count the selected features.
            if (partnerLayer.SelectionCount == 0)
            {
                FileFunctions.WriteLine("Error: Partner not found in partner table.");
                return false;
            }
            else if (partnerLayer.SelectionCount > 1)
            {
                FileFunctions.WriteLine("Error: Duplicate entries for partner '" + partnerName + "' in the partner table.");
                return false;
            }

            // Replace the partner shortname in the output names.
            partnerFolder = partnerFolder.Replace("%partner%", partnerAbbr, StringComparison.OrdinalIgnoreCase);
            gdbName = gdbName.Replace("%partner%", partnerAbbr, StringComparison.OrdinalIgnoreCase);

            // Set up the output folder.
            string outFolder = defaultPath + @"\" + partnerFolder;
            if (FileFunctions.DirExists(outFolder))
            {
                FileFunctions.WriteLine("Writing to output path '" + outFolder + "'.");
            }
            else
            {
                FileFunctions.WriteLine("Creating output path '" + outFolder + "'.");
                try
                {
                    Directory.CreateDirectory(outFolder);
                }
                catch (Exception ex)
                {
                    FileFunctions.WriteLine("Error: Cannot create directory '" + outFolder + "'. System error: " + ex.Message);
                    return false;
                }
            }

            // Log the GIS output formats required.
            string gisFormat = partner.GISFormat?.ToUpper().Trim();
            if (!string.IsNullOrEmpty(gisFormat))
                FileFunctions.WriteLine("GIS output format(s) required: " + gisFormat);

            // Log the export formats required.
            string exportFormat = partner.ExportFormat?.ToUpper().Trim();
            if (!string.IsNullOrEmpty(exportFormat))
                FileFunctions.WriteLine("Export format(s) required: " + exportFormat);

            //------------------------------------------------------------------
            // Let's start the SQL layers.
            //------------------------------------------------------------------

            // If at least one SQL table is selected).
            if (_selectedSQLLayers.Count > 0)
            {
                // Trigger the spatial selection.
                long tableCount = await PerformSpatialSelectionAsync(partner, _defaultSchema, selectionTypeNum, useCentroids);

                if (tableCount > 0)
                {
                    FileFunctions.WriteLine(string.Format("{0:n0}", tableCount) + " records selected.");
                    FileFunctions.WriteLine("");

                    foreach (SQLLayer sqlLayer in _selectedSQLLayers)
                    {
                        _dockPane.ProgressUpdate("Processing '" + partnerName + "'...", _extractCnt, _extractTot);

                        _extractCnt += 1;
                        FileFunctions.WriteLine("Starting process " + _extractCnt + " of " + _extractTot + " ...");

                        // Process the required outputs from the spatial selection.
                        if (!await ProcessSQLLayerAsync(partner, sqlLayer, applyExclusionClause, outFolder, gdbName, arcGISFolder, csvFolder, txtFolder))
                        {
                            // Continue but flag the error.
                            _extractErrors = true;
                        }

                        FileFunctions.WriteLine("Completed process " + _extractCnt + " of " + _extractTot + ".");
                        FileFunctions.WriteLine("");
                    }
                }
                else if (tableCount == 0)
                {
                    FileFunctions.WriteLine("Procedure returned no records.");
                }
                else
                {
                    return false;
                }

                FileFunctions.WriteLine("");

                // Clean up the sptial table after processing the partner.
                if (!await ClearSpatialTableAsync(_defaultSchema, sqlTable, _userID))
                {
                    // Continue but flag the error.
                    _extractErrors = true;
                }
            }

            //------------------------------------------------------------------
            // Let's do the GIS layers.
            //------------------------------------------------------------------

            // If at least one map layer is selected).
            if (_selectedMapLayers.Count > 0)
            {
                foreach (MapLayer mapLayer in _selectedMapLayers)
                {
                    _dockPane.ProgressUpdate("Processing '" + partnerName + "'...", _extractCnt, _extractTot);

                    _extractCnt += 1;
                    FileFunctions.WriteLine("Starting process " + _extractCnt + " of " + _extractTot + " ...");

                    // Process the required outputs from the GIS layers.
                    if (!await ProcessMapLayerAsync(partner, mapLayer, outFolder, gdbName, arcGISFolder, csvFolder, txtFolder))
                    {
                        // Continue but flag the error.
                        _extractErrors = true;
                    }

                    // Clear the selection in the input layer.
                    await _mapFunctions.ClearLayerSelectionAsync(mapLayer.LayerName);

                    FileFunctions.WriteLine("Completed process " + _extractCnt + " of " + _extractTot + ".");
                    FileFunctions.WriteLine("");
                }
            }

            return true;
        }

        /// <summary>
        /// Process the required SQL layers for the current partner.
        /// </summary>
        /// <param name="partner"></param>
        /// <param name="sqlLayer"></param>
        /// <param name="applyExclusionClause"></param>
        /// <param name="outFolder"></param>
        /// <param name="gdbName"></param>
        /// <param name="arcGISFolder"></param>
        /// <param name="csvFolder"></param>
        /// <param name="txtFolder"></param>
        /// <returns>The task returns true if successful, false otherwise.</returns>
        private async Task<bool> ProcessSQLLayerAsync(Partner partner, SQLLayer sqlLayer, bool applyExclusionClause, string outFolder,
            string gdbName, string arcGISFolder, string csvFolder, string txtFolder)
        {
            // Get the partner details.
            string partnerAbbr = partner.ShortName;
            string gisFormat = partner.GISFormat?.ToUpper().Trim();
            string exportFormat = partner.ExportFormat?.ToUpper().Trim();
            string sqlTable = partner.SQLTable;
            string sqlFiles = partner.SQLFiles?.Trim();

            // Get the SQL layer details.
            string nodeName = sqlLayer.NodeName;
            string outputTable = sqlLayer.OutputName;
            string outputType = sqlLayer.OutputType?.ToUpper().Trim();
            string outputColumns = sqlLayer.Columns;
            string whereClause = sqlLayer.WhereClause;
            string orderClause = sqlLayer.OrderColumns;
            string macroName = sqlLayer.MacroName;
            string macroParm = sqlLayer.MacroParms;

            // Check the partner requires something.
            if (((string.IsNullOrEmpty(gisFormat)) && (string.IsNullOrEmpty(exportFormat)) && (string.IsNullOrEmpty(outputType))) || (string.IsNullOrEmpty(sqlFiles)))
            {
                FileFunctions.WriteLine("Skipping output = '" + nodeName + "' - not required.");
                return true;
            }

            // Does the partner want this layer?
            if (!sqlFiles.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries).Contains(nodeName.Trim(), StringComparer.CurrentCultureIgnoreCase) && !sqlFiles.Equals("all", StringComparison.CurrentCultureIgnoreCase))
            {
                FileFunctions.WriteLine("Skipping output = '" + nodeName + "' - not required.");
                return true;
            }

            // Replace any date variables in the output name.
            outputTable = outputTable.Replace("%dd%", _dateDD).Replace("%mm%", _dateMM).Replace("%mmm%", _dateMMM).Replace("%mmmm%", _dateMMMM);
            outputTable = outputTable.Replace("%yy%", _dateYY).Replace("%qq%", _dateQQ).Replace("%yyyy%", _dateYYYY).Replace("%ffff%", _dateFFFF);

            // Replace the partner shortname in the output name.
            outputTable = outputTable.Replace("%partner%", partnerAbbr, StringComparison.OrdinalIgnoreCase);

            // Set the output file names.
            string pointFeatureClass = _defaultSchema + "." + sqlTable + "_" + _userID + "_point";
            string polyFeatureClass = _defaultSchema + "." + sqlTable + "_" + _userID + "_poly";
            string flatTable = _defaultSchema + "." + sqlTable + "_" + _userID + "_flat";

            string inPoints = _sdeFile + @"\" + pointFeatureClass;
            string inPolys = _sdeFile + @"\" + polyFeatureClass;
            string inFlatTable = _sdeFile + @"\" + flatTable;

            FileFunctions.WriteLine("Processing output '" + nodeName + "' ...");

            // Is the output spatial and do we need to split for polys/points?
            bool isSpatial = false;
            bool isSplit = false;

            // Check if there is a geometry field in the input
            // table that will be returned.
            string inputTable = _defaultSchema + "." + sqlTable + "_" + _userID;
            string spatialColumn = await IsSQLTableSpatialAsync(inputTable, outputColumns);

            // Set if the output will be spatial and split.
            if (spatialColumn != null)
            {
                isSpatial = true;
                isSplit = true;
            }

            // Add the exclusion clause if required.
            if (applyExclusionClause && !string.IsNullOrEmpty(_exclusionClause))
            {
                if (string.IsNullOrEmpty(whereClause))
                    whereClause = _exclusionClause;
                else
                    whereClause = "(" + whereClause + ") AND (" + _exclusionClause + ")";
            }

            // Write the parameters to the log file.
            FileFunctions.WriteLine(string.Format("Column names are '{0}'.", outputColumns));
            if (!string.IsNullOrEmpty(whereClause))
                FileFunctions.WriteLine(string.Format("Where clause is '{0}'.", whereClause.Replace("\r\n", " ")));
            else
                FileFunctions.WriteLine("No where clause is specified.");
            if (!string.IsNullOrEmpty(orderClause))
                FileFunctions.WriteLine(string.Format("Order by clause is '{0}'.", orderClause.Replace("\r\n", " ")));
            else
                FileFunctions.WriteLine("No order by clause is specified.");
            if (isSplit)
                FileFunctions.WriteLine("Data will be split into points and polygons.");

            // Set the map output format.
            string mapOutputFormat = gisFormat;
            if (outputType is "GDB" or "SHP" or "DBF" or "GPKG")
            {
                FileFunctions.WriteLine("Overriding the output type with '" + outputType + "' ...");
                mapOutputFormat = outputType;
            }

            bool checkOutputSize = false;
            if (mapOutputFormat is "SHP" or "DBF")
                checkOutputSize = true;

            // Run the stored procedure to perform the sub-selection.
            // This will split the output into points and polygons if spatial.
            if (!await PerformSubsetSelectionAsync(isSpatial, isSplit, _defaultSchema, sqlTable,
                outputColumns, whereClause, null, orderClause, _userID, checkOutputSize))
                return false;

            // Override the output format if a non-spatial shapefile.
            if ((!isSpatial) && (mapOutputFormat == "SHP"))
                mapOutputFormat = "DBF";

            // Set the output path.
            string outPath = outFolder;
            if (!string.IsNullOrEmpty(arcGISFolder))
                outPath = outFolder + @"\" + arcGISFolder;

            // Set the map output names depending on the output format.
            string outPoints = outputTable;
            string outPolys = outputTable;
            string outFlat = outputTable;
            switch (mapOutputFormat)
            {
                case "GDB":
                    if (isSpatial)
                        mapOutputFormat = "Geodatabase FC";
                    else
                        mapOutputFormat = "Geodatabase Table";

                    outPoints = outputTable + _outputPointSuffix;
                    outPolys = outputTable + _outputPolySuffix;
                    outFlat = outputTable;
                    break;

                case "GPKG":
                    mapOutputFormat = "GeoPackage";

                    outPoints = outputTable + _outputPointSuffix;
                    outPolys = outputTable + _outputPolySuffix;
                    outFlat = outputTable;
                    break;

                case "SHP":
                    mapOutputFormat = "Shapefile";

                    outPoints = outputTable + _outputPointSuffix + ".shp";
                    outPolys = outputTable + _outputPolySuffix + ".shp";
                    outFlat = outputTable + ".dbf";
                    break;

                case "DBF":
                    outPoints = outputTable + _outputPointSuffix + ".dbf";
                    outPolys = outputTable + _outputPolySuffix + ".dbf";
                    outFlat = outputTable + ".dbf";
                    break;

                case "":
                    break;

                default:
                    FileFunctions.WriteLine("Error: Unknown output format '" + mapOutputFormat + "'.");
                    return false;
            }

            // Output the map results if required.
            if (!string.IsNullOrEmpty(mapOutputFormat))
            {
                if (!await CreateSQLOutput(outputTable, mapOutputFormat, outPath, gdbName, isSpatial, inPoints, inPolys, inFlatTable, outPoints, outPolys, outFlat))
                {
                    return false;
                }
            }

            // Set the export output format.
            string exportOutputFormat = exportFormat;
            if (outputType is "CSV" or "TXT")
            {
                FileFunctions.WriteLine("Overriding the export type with '" + outputType + "' ...");
                exportOutputFormat = outputType;
            }

            // Reset the output path.
            outPath = outFolder;

            // Set the export output name depending on the output format.
            string expFile = outputTable;
            switch (exportOutputFormat)
            {
                case "CSV":
                    if (!string.IsNullOrEmpty(csvFolder))
                        outPath = outFolder + @"\" + csvFolder;
                    expFile = outputTable + ".csv";
                    break;

                case "TXT":
                    if (!string.IsNullOrEmpty(txtFolder))
                        outPath = outFolder + @"\" + txtFolder;
                    expFile = outputTable + ".txt";
                    break;

                case "":
                    break;

                default:
                    FileFunctions.WriteLine("Error: Unknown export format '" + exportOutputFormat + "'.");

                    return false;
            }

            // Export the text results if required.
            if (!string.IsNullOrEmpty(exportOutputFormat))
            {
                if (!await CreateMapExport(outputTable, exportOutputFormat, outPath, expFile, outputColumns))
                {
                    return false;
                }

                // Trigger the macro if one exists
                if (!string.IsNullOrEmpty(macroName))
                {
                    FileFunctions.WriteLine("Processing the export file ...");

                    if (!StartProcess(macroName, macroParm, outPath, expFile))
                    {
                        FileFunctions.WriteLine("Error: Executing vbscript macro '" + macroName + "'.");

                        return false;
                    }
                }
            }

            return true;
        }

        /// <summary>
        /// Create the SQL output for the current partner.
        /// </summary>
        /// <param name="outputTable"></param>
        /// <param name="mapOutputFormat"></param>
        /// <param name="outPath"></param>
        /// <param name="isSpatial"></param>
        /// <param name="inPoints"></param>
        /// <param name="inPolys"></param>
        /// <param name="inFlatTable"></param>
        /// <param name="outPoints"></param>
        /// <param name="outPolys"></param>
        /// <param name="outFlat"></param>
        /// <returns>The task returns true if successful, false otherwise.</returns>
        private async Task<bool> CreateSQLOutput(string outputTable, string mapOutputFormat, string outPath, string gdbName,
            bool isSpatial, string inPoints, string inPolys, string inFlatTable, string outPoints, string outPolys, string outFlat)
        {
            FileFunctions.WriteLine("Extracting '" + outputTable + "' ...");

            // Create the output path.
            if (!FileFunctions.DirExists(outPath))
            {
                try
                {
                    Directory.CreateDirectory(outPath);
                }
                catch (Exception ex)
                {
                    FileFunctions.WriteLine("Error: Cannot create directory '" + outPath + "'. System error: " + ex.Message);
                    return false;
                }
            }

            // If the output is in a geodatabase.
            if (mapOutputFormat == "Geodatabase FC")
            {
                // Update the output path to include the geodatabase name.
                outPath = outPath + "\\" + gdbName + ".gdb";

                // Check the output geodatabase exists.
                if (!FileFunctions.DirExists(outPath))
                {
                    FileFunctions.WriteLine("Creating output geodatabase ...");

                    if (ArcGISFunctions.CreateFileGeodatabase(outPath) == null)
                    {
                        FileFunctions.WriteLine("Error: Creating output geodatabase '" + outPath + "'.");
                        return false;
                    }

                    FileFunctions.WriteLine("Output geodatabase created.");
                }
            }
            // If the output is in a GeoPackage.
            else if (mapOutputFormat == "GeoPackage")
            {
                // Update the output path to include the GeoPackage name.
                outPath = outPath + "\\" + gdbName + ".gpkg";

                // Check the output GeoPackage exists.
                if (!FileFunctions.FileExists(outPath))
                {
                    FileFunctions.WriteLine("Creating output GeoPackage ...");

                    if (!await ArcGISFunctions.CreateGeoPackageAsync(outPath))
                    {
                        FileFunctions.WriteLine("Error: Creating output GeoPackage '" + outPath + "'.");
                        return false;
                    }

                    FileFunctions.WriteLine("Output GeoPackage created.");
                }
            }

            // Output the spatial results.
            if (isSpatial)
            {
                if (mapOutputFormat != "DBF")
                {
                    // Export the points.
                    if (_pointCount > 0)
                    {
                        if (!await ArcGISFunctions.CopyFeaturesAsync(inPoints, outPath + @"\" + outPoints, false))
                        {
                            FileFunctions.WriteLine("Error: Outputing '" + inPoints + "' to '" + outPath + @"\" + outPoints + "'.");
                            return false;
                        }

                        // If metadata .xml file exists delete it.
                        string xmlOutFile = outPath + @"\" + outPoints + ".xml";
                        if (FileFunctions.FileExists(xmlOutFile))
                            FileFunctions.DeleteFile(xmlOutFile); // Not checking for success at the moment.
                    }

                    // Export the polygons.
                    if (_polyCount > 0)
                    {
                        if (!await ArcGISFunctions.CopyFeaturesAsync(inPolys, outPath + @"\" + outPolys, false))
                        {
                            FileFunctions.WriteLine("Error: Outputing '" + inPolys + "' to '" + outPath + @"\" + outPolys + "'");
                            return false;
                        }

                        // If metadata .xml file exists delete it.
                        string xmlOutFile = outPath + @"\" + outPolys + ".xml";
                        if (FileFunctions.FileExists(xmlOutFile))
                            FileFunctions.DeleteFile(xmlOutFile); // Not checking for success at the moment.
                    }
                }
                else
                {
                    // Export the points.
                    if (_pointCount > 0)
                    {
                        if (!await ArcGISFunctions.CopyTableAsync(inPoints, outPath + @"\" + outPoints, false))
                        {
                            FileFunctions.WriteLine("Error: Outputing '" + inPoints + "' to '" + outPath + @"\" + outPoints + "'");
                            return false;
                        }

                        // If metadata .xml file exists delete it.
                        string xmlOutFile = outPath + @"\" + outPoints + ".xml";
                        if (FileFunctions.FileExists(xmlOutFile))
                            FileFunctions.DeleteFile(xmlOutFile); // Not checking for success at the moment.
                    }

                    // Export the polygons.
                    if (_polyCount > 0)
                    {
                        if (!await ArcGISFunctions.CopyTableAsync(inPolys, outPath + @"\" + outPolys, false))
                        {
                            FileFunctions.WriteLine("Error: Outputing '" + inPolys + "' to '" + outPath + @"\" + outPolys + "'");
                            return false;
                        }

                        // If metadata .xml file exists delete it.
                        string xmlOutFile = outPath + @"\" + outPolys + ".xml";
                        if (FileFunctions.FileExists(xmlOutFile))
                            FileFunctions.DeleteFile(xmlOutFile); // Not checking for success at the moment.
                    }
                }
            }
            else // Output the non-spatial results.
            {
                if (!await ArcGISFunctions.CopyTableAsync(inFlatTable, outPath + @"\" + outFlat, false))
                {
                    FileFunctions.WriteLine("Error: Outputing '" + inFlatTable + "' to '" + outPath + @"\" + outFlat + "'");
                    return false;
                }

                // If metadata .xml file exists delete it.
                string xmlOutFile = outPath + @"\" + outFlat + ".xml";
                if (FileFunctions.FileExists(xmlOutFile))
                    FileFunctions.DeleteFile(xmlOutFile); // Not checking for success at the moment.
            }

            FileFunctions.WriteLine("Extract complete.");

            return true;
        }

        /// <summary>
        /// Create the SQL export for the current partner.
        /// </summary>
        /// <param name="outputTable"></param>
        /// <param name="exportOutputFormat"></param>
        /// <param name="outPath"></param>
        /// <param name="isSpatial"></param>
        /// <param name="inPoints"></param>
        /// <param name="inPolys"></param>
        /// <param name="inFlatTable"></param>
        /// <param name="expFile"></param>
        /// <returns>The task returns true if successful, false otherwise.</returns>
        private async Task<bool> CreateSQLExport(string outputTable, string exportOutputFormat, string outPath,
            bool isSpatial, string inPoints, string inPolys, string inFlatTable, string expFile)
        {
            FileFunctions.WriteLine("Exporting '" + outputTable + "' ...");

            // Create the output path.
            if (!FileFunctions.DirExists(outPath))
            {
                try
                {
                    Directory.CreateDirectory(outPath);
                }
                catch (Exception ex)
                {
                    FileFunctions.WriteLine("Error: Cannot create directory '" + outPath + "'. System error: " + ex.Message);
                    return false;
                }
            }

            // Output the spatial results.
            if (isSpatial)
            {
                // If schema.ini file exists delete it.
                string strIniFile = FileFunctions.GetDirectoryName(expFile) + "\\schema.ini";
                if (FileFunctions.FileExists(strIniFile))
                    FileFunctions.DeleteFile(strIniFile); // Not checking for success at the moment.

                bool blAppend = false;
                // Export the points.
                if (_pointCount > 0)
                {
                    bool result;
                    if (exportOutputFormat == "TXT")
                        result = await _sqlFunctions.CopyToTabAsync(inPoints, expFile, true, false);
                    else
                        result = await _sqlFunctions.CopyToCSVAsync(inPoints, expFile, true, false);

                    if (!result)
                    {
                        FileFunctions.WriteLine("Error: Exporting '" + inPoints + "' to '" + expFile + "'");
                        return false;
                    }

                    blAppend = true;
                }

                // Also export the polygons - append if necessary
                if (_polyCount > 0)
                {
                    bool result;
                    if (exportOutputFormat == "TXT")
                        result = await _sqlFunctions.CopyToTabAsync(inPolys, expFile, true, blAppend);
                    else
                        result = await _sqlFunctions.CopyToCSVAsync(inPolys, expFile, true, blAppend);

                    if (!result)
                    {
                        FileFunctions.WriteLine("Error: Exporting '" + inPolys + "' to '" + expFile + "'");
                        return false;
                    }
                }

                // If metadata .xml file exists delete it.
                string strXmlFile = expFile + ".xml";
                if (FileFunctions.FileExists(strXmlFile))
                    FileFunctions.DeleteFile(strXmlFile); // Not checking for success at the moment.
            }
            else // Output the non-spatial results.
            {
                bool result;
                if (exportOutputFormat == "TXT")
                    result = await _sqlFunctions.CopyToTabAsync(inFlatTable, expFile, false, false);
                else
                    result = await _sqlFunctions.CopyToCSVAsync(inFlatTable, expFile, false, false);

                if (!result)
                {
                    FileFunctions.WriteLine("Error: Exporting '" + inFlatTable + "' to '" + expFile + "'");
                    return false;
                }

                // If metadata .xml file exists delete it.
                string strXmlFile = expFile + ".xml";
                if (FileFunctions.FileExists(strXmlFile))
                    FileFunctions.DeleteFile(strXmlFile); // Not checking for success at the moment.
            }

            FileFunctions.WriteLine("Export complete.");

            return true;
        }

        /// <summary>
        /// Process the required map layers for the current partner.
        /// </summary>
        /// <param name="partner"></param>
        /// <param name="mapLayer"></param>
        /// <param name="outFolder"></param>
        /// <param name="gdbName"></param>
        /// <param name="arcGISFolder"></param>
        /// <param name="csvFolder"></param>
        /// <param name="txtFolder"></param>
        /// <returns>The task returns true if successful, false otherwise.</returns>
        private async Task<bool> ProcessMapLayerAsync(Partner partner, MapLayer mapLayer, string outFolder,
            string gdbName, string arcGISFolder, string csvFolder, string txtFolder)
        {
            // Get the partner details.
            string partnerAbbr = partner.ShortName;
            string gisFormat = partner.GISFormat?.ToUpper().Trim();
            string exportFormat = partner.ExportFormat?.ToUpper().Trim();
            string mapFiles = partner.MapFiles?.Trim();

            // Get the map layer details.
            string nodeName = mapLayer.NodeName;
            string layerName = mapLayer.LayerName;
            string outputTable = mapLayer.OutputName;
            string outputType = mapLayer.OutputType?.ToUpper().Trim();
            string outputColumns = mapLayer.Columns;
            string whereClause = mapLayer.WhereClause;
            string orderClause = mapLayer.OrderColumns;
            string macroName = mapLayer.MacroName;
            string macroParm = mapLayer.MacroParms;

            // Check the partner requires something.
            if (((string.IsNullOrEmpty(gisFormat)) && (string.IsNullOrEmpty(exportFormat)) && (string.IsNullOrEmpty(outputType))) || (string.IsNullOrEmpty(mapFiles)))
            {
                FileFunctions.WriteLine("Skipping output = '" + nodeName + "' - not required.");
                return true;
            }

            // Does the partner want this layer?
            if (!mapFiles.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries).Contains(nodeName.Trim(), StringComparer.CurrentCultureIgnoreCase) && !mapFiles.Equals("all", StringComparison.CurrentCultureIgnoreCase))
            {
                FileFunctions.WriteLine("Skipping output = '" + nodeName + "' - not required.");
                return true;
            }

            // Replace any date variables in the output name.
            outputTable = outputTable.Replace("%dd%", _dateDD).Replace("%mm%", _dateMM).Replace("%mmm%", _dateMMM).Replace("%mmmm%", _dateMMMM);
            outputTable = outputTable.Replace("%yy%", _dateYY).Replace("%qq%", _dateQQ).Replace("%yyyy%", _dateYYYY).Replace("%ffff%", _dateFFFF);

            // Replace the partner shortname in the output name.
            outputTable = outputTable.Replace("%partner%", partnerAbbr, StringComparison.OrdinalIgnoreCase);

            // Build a list of all of the columns required.
            List<string> mapFields = [];
            List<string> rawFields = [.. outputColumns.Split(',')];
            foreach (string mapField in rawFields)
            {
                mapFields.Add(mapField.Trim());
            }

            FileFunctions.WriteLine("Processing output '" + nodeName + "' ...");

            FileFunctions.WriteLine(string.Format("Column names are '{0}'.", outputColumns));
            if (!string.IsNullOrEmpty(whereClause))
                FileFunctions.WriteLine(string.Format("Where clause is '{0}'.", whereClause.Replace("\r\n", " ")));
            else
                FileFunctions.WriteLine("No where clause is specified.");
            if (!string.IsNullOrEmpty(orderClause))
                FileFunctions.WriteLine(string.Format("Order by clause is '{0}'.", orderClause.Replace("\r\n", " ")));
            else
                FileFunctions.WriteLine("No order by clause is specified.");

            FileFunctions.WriteLine("Executing spatial selection ...");

            // Get the full layer path (in case it's nested in one or more groups).
            string mapLayerPath = await _mapFunctions.GetLayerPathAsync(layerName);

            // Get the full layer path (in case it's nested in one or more groups).
            string partnerLayerPath = await _mapFunctions.GetLayerPathAsync(_partnerTable);

            // Firstly do the spatial selection.
            if (!await MapFunctions.SelectLayerByLocationAsync(mapLayerPath, partnerLayerPath))
            {
                FileFunctions.WriteLine("Error: Creating selection using spatial query.");
                return false;
            }

            // Find the map layer by name.
            FeatureLayer inputLayer = await _mapFunctions.FindLayerAsync(layerName);

            if (inputLayer == null)
            {
                FileFunctions.WriteLine("Error: Finding map layer '" + layerName + "'.");
                return false;
            }

            // Refine the selection by attributes (if required).
            if (inputLayer.SelectionCount > 0 && !string.IsNullOrEmpty(whereClause))
            {
                FileFunctions.WriteLine("Refining selection with criteria " + whereClause + " ...");

                if (!await _mapFunctions.SelectLayerByAttributesAsync(layerName, whereClause, SelectionCombinationMethod.And))
                {
                    FileFunctions.WriteLine("Error: Creating subset selection using attribute query.");
                    return false;
                }
            }

            // Count the selected features.
            int featureCount = inputLayer.SelectionCount;

            // If there is no selection then exit.
            if (featureCount == 0)
            {
                FileFunctions.WriteLine("No features selected in '" + layerName + "'.");
                return true;
            }

            FileFunctions.WriteLine(string.Format("{0:n0}", featureCount) + " features selected.");

            // Set the map output format.
            string mapOutputFormat = gisFormat;
            if (outputType is "GDB" or "SHP" or "DBF" or "GPKG")
            {
                FileFunctions.WriteLine("Overriding the output type with '" + outputType + "' ...");
                mapOutputFormat = outputType;
            }

            // Flag the output to be deleted later if only an export is required.
            bool deleteOutput = false;
            if (((string.IsNullOrEmpty(mapOutputFormat)) && ((exportFormat is "CSV" or "TXT")) || (outputType is "CSV" or "TXT")))
                deleteOutput = true;

            // Set the output format if an export is required but no output.
            if ((string.IsNullOrEmpty(mapOutputFormat)) && ((exportFormat is "CSV" or "TXT") || (outputType is "CSV" or "TXT")))
                mapOutputFormat = "SHP";

            // Set the output path.
            string outPath = outFolder;
            if (!string.IsNullOrEmpty(arcGISFolder))
                outPath = outFolder + @"\" + arcGISFolder;

            // Set the map output names depending on the output format.
            string outFile = outputTable;
            switch (mapOutputFormat)
            {
                case "GDB":
                    mapOutputFormat = "Geodatabase FC";
                    outFile = outputTable;
                    break;

                case "GPKG":
                    mapOutputFormat = "GeoPackage";
                    outFile = outputTable;
                    break;

                case "SHP":
                    mapOutputFormat = "Shapefile";
                    outFile = outputTable + ".shp";
                    break;

                case "DBF":
                    outFile = outputTable + ".dbf";
                    break;

                case "":
                    break;

                default:
                    FileFunctions.WriteLine("Error: Unknown output format '" + mapOutputFormat + "'.");
                    return false;
            }

            // Output the map results if required.
            if (!string.IsNullOrEmpty(mapOutputFormat))
            {
                if (!await CreateMapOutput(mapLayerPath, outputTable, mapOutputFormat, outPath, gdbName, outFile))
                    return false;

                // Drop non-required fields.
                if (!await _mapFunctions.KeepSelectedFieldsAsync(outputTable, mapFields))
                {
                    FileFunctions.WriteLine("Error: Removing unwanted fields.");
                    {
                        // Remove and delete the feature layer from the map.
                        await ClearMapTablesAsync(outputTable, outPath + @"\" + outFile, deleteOutput);

                        return false;
                    }
                }
            }

            // Set the export output format.
            string exportOutputFormat = exportFormat;
            if (outputType is "CSV" or "TXT")
            {
                FileFunctions.WriteLine("Overriding the export type with '" + outputType + "' ...");
                exportOutputFormat = outputType;
            }

            // Set the export path.
            string expPath = outFolder;

            // Set the default export file name.
            string expFile = outputTable;

            // Set the export output name depending on the output format.
            switch (exportOutputFormat)
            {
                case "CSV":
                    if (!string.IsNullOrEmpty(csvFolder))
                        expPath = outFolder + @"\" + csvFolder;
                    expFile = outputTable + ".csv";
                    break;

                case "TXT":
                    if (!string.IsNullOrEmpty(txtFolder))
                        expPath = outFolder + @"\" + txtFolder;
                    expFile = outputTable + ".txt";
                    break;

                case "":
                    break;

                default:
                    FileFunctions.WriteLine("Error: Unknown export format '" + exportOutputFormat + "'.");

                    // Remove and delete the feature layer from the map.
                    await ClearMapTablesAsync(outputTable, outPath + @"\" + outFile, deleteOutput);

                    return false;
            }

            // Export the text results if required.
            if (!string.IsNullOrEmpty(exportOutputFormat))
            {
                if (!await CreateMapExport(outputTable, exportOutputFormat, expPath, expFile, outputColumns))
                {
                    // Remove and delete the feature layer from the map.
                    await ClearMapTablesAsync(outputTable, outPath + @"\" + outFile, deleteOutput);

                    return false;
                }

                // Trigger the macro if one exists.
                if (!string.IsNullOrEmpty(macroName))
                {
                    FileFunctions.WriteLine("Processing the export file ...");

                    if (!StartProcess(macroName, macroParm, expPath, expFile))
                    {
                        FileFunctions.WriteLine("Error: Executing vbscript macro '" + macroName + "'.");
                        {
                            // Remove and delete the feature layer from the map.
                            await ClearMapTablesAsync(outputTable, outPath + @"\" + outFile, deleteOutput);

                            return false;
                        }
                    }
                }
            }

            // If the output is in a geodatabase.
            if (mapOutputFormat == "Geodatabase FC")
            {
                // Update the output path to include the geodatabase name.
                outPath = outPath + "\\" + gdbName + ".gdb";
            }
            // If the output is in a GeoPackage.
            else if (mapOutputFormat == "GeoPackage")
            {
                // Update the output path to include the GeoPackage name.
                outPath = outPath + "\\" + gdbName + ".gpkg";
            }

            // Remove and delete the feature layer from the map.
            await ClearMapTablesAsync(outputTable, outPath + @"\" + outFile, deleteOutput);

            return true;
        }

        /// <summary>
        /// Create the map output for the current partner.
        /// </summary>
        /// <param name="layerName"></param>
        /// <param name="outputTable"></param>
        /// <param name="mapOutputFormat"></param>
        /// <param name="outPath"></param>
        /// <param name="gdbName"></param>
        /// <param name="outFile"></param>
        /// <returns>The task returns true if successful, false otherwise.</returns>
        private static async Task<bool> CreateMapOutput(string layerName, string outputTable, string mapOutputFormat,
            string outPath, string gdbName, string outFile)
        {
            FileFunctions.WriteLine("Extracting '" + outputTable + "' ...");

            // Create the output path.
            if (!FileFunctions.DirExists(outPath))
            {
                try
                {
                    Directory.CreateDirectory(outPath);
                }
                catch (Exception ex)
                {
                    FileFunctions.WriteLine("Error: Cannot create directory '" + outPath + "'. System error: " + ex.Message);
                    return false;
                }
            }

            // If the output is in a geodatabase.
            if (mapOutputFormat == "Geodatabase FC")
            {
                // Update the output path to include the geodatabase name.
                outPath = outPath + "\\" + gdbName + ".gdb";

                // Check the output geodatabase exists.
                if (!FileFunctions.DirExists(outPath))
                {
                    FileFunctions.WriteLine("Creating output geodatabase ...");

                    if (ArcGISFunctions.CreateFileGeodatabase(outPath) == null)
                    {
                        FileFunctions.WriteLine("Error: Creating output geodatabase '" + outPath + "'.");
                        return false;
                    }

                    FileFunctions.WriteLine("Output geodatabase created.");
                }
            }

            // If the output is in a GeoPackage.
            if (mapOutputFormat == "GeoPackage")
            {
                // Update the output path to include the GeoPackage name.
                outPath = outPath + "\\" + gdbName + ".gpkg";

                // Check the output GeoPackage exists.
                if (!FileFunctions.FileExists(outPath))
                {
                    FileFunctions.WriteLine("Creating output GeoPackage ...");

                    if (!await ArcGISFunctions.CreateGeoPackageAsync(outPath))
                    {
                        FileFunctions.WriteLine("Error: Creating output GeoPackage '" + outPath + "'.");
                        return false;
                    }

                    FileFunctions.WriteLine("Output GeoPackage created.");
                }
            }

            // Output the features.
            if (!await ArcGISFunctions.CopyFeaturesAsync(layerName, outPath + @"\" + outFile, true))
            {
                FileFunctions.WriteLine("Error: Outputing '" + layerName + "' to '" + outPath + @"\" + outFile + "'.");
                return false;
            }

            // If metadata .xml file exists delete it.
            string xmlOutFile = outPath + @"\" + outFile + ".xml";
            if (FileFunctions.FileExists(xmlOutFile))
                FileFunctions.DeleteFile(xmlOutFile); // Not checking for success at the moment.

            FileFunctions.WriteLine("Extract complete.");

            return true;
        }

        /// <summary>
        /// Create the map export for the current partner.
        /// </summary>
        /// <param name="outputTable"></param>
        /// <param name="exportOutputFormat"></param>
        /// <param name="outPath"></param>
        /// <param name="expFile"></param>
        /// <param name="outputColumns"></param>
        /// <returns>The task returns true if successful, false otherwise.</returns>
        private async Task<bool> CreateMapExport(string outputTable, string exportOutputFormat, string outPath,
            string expFile, string outputColumns)
        {
            FileFunctions.WriteLine("Exporting '" + outputTable + "' ...");

            // Create the output path.
            if (!FileFunctions.DirExists(outPath))
            {
                try
                {
                    Directory.CreateDirectory(outPath);
                }
                catch (Exception ex)
                {
                    FileFunctions.WriteLine("Error: Cannot create directory '" + outPath + "'. System error: " + ex.Message);
                    return false;
                }
            }

            // If schema.ini file exists delete it.
            string strIniFile = FileFunctions.GetDirectoryName(outPath) + "\\schema.ini";
            if (FileFunctions.FileExists(strIniFile))
                FileFunctions.DeleteFile(strIniFile); // Not checking for success at the moment.

            // Export the features.
            int result;
            if (exportOutputFormat == "TXT")
                result = await _mapFunctions.CopyFCToTextFileAsync(outputTable, outPath + @"\" + expFile, outputColumns, null, "\t", false, false);
            else
                result = await _mapFunctions.CopyFCToTextFileAsync(outputTable, outPath + @"\" + expFile, outputColumns, null, ",", false, true);

            if (result <= 0)
            {
                FileFunctions.WriteLine("Error exporting '" + outputTable + "' to '" + outPath + @"\" + expFile + "'.");
                return false;
            }

            // If metadata .xml file exists delete it.
            string strXmlFile = outPath + @"\" + expFile + ".xml";
            if (FileFunctions.FileExists(strXmlFile))
                FileFunctions.DeleteFile(strXmlFile); // Not checking for success at the moment.

            FileFunctions.WriteLine("Export complete.");
            return true;
        }

        /// <summary>
        /// Perform the spatial selection via a stored procedure.
        /// </summary>
        /// <param name="partner">The partner object providing SQL table and abbreviation info.</param>
        /// <param name="schema">The target schema name (e.g., 'dbo').</param>
        /// <param name="selectionTypeNum">An integer representing the selection type.</param>
        /// <param name="useCentroids">Whether to use centroids in the spatial query.</param>
        /// <returns>The task returns the count of selected features, or -1 if an error occurs.</returns>
        internal async Task<long> PerformSpatialSelectionAsync(Partner partner, string schema, int selectionTypeNum, bool useCentroids)
        {
            // Get the partner abbreviation and source table name.
            string partnerAbbr = partner.ShortName;
            string sqlTable = partner.SQLTable;

            // Define the name of the output table created by the procedure.
            string sqlOutputTable = schema + "." + sqlTable + "_" + _userID;

            // Get the stored procedure name for spatial selection.
            string storedProcedureName = _spatialStoredProcedure;

            // Validate the partner table.
            if (string.IsNullOrEmpty(sqlTable))
            {
                FileFunctions.WriteLine("Skipping SQL outputs - table name is blank.");
                return -1;
            }

            if (!_sqlTableNames.Contains(sqlTable))
            {
                FileFunctions.WriteLine($"Skipping SQL outputs - table '{sqlTable}' - not found.");
                return -1;
            }

            FileFunctions.WriteLine($"Executing SQL spatial selection from '{sqlTable}' ...");

            // Build the stored procedure parameters.
            var parameters = new Dictionary<string, object>
            {
                ["Schema"] = schema,
                ["PartnerTable"] = _partnerTable,
                ["PartnerColumn"] = _shortColumn,
                ["Partner"] = partnerAbbr,
                ["TagsColumn"] = _tagsColumn,
                ["PartnerSpatialColumn"] = _spatialColumn,
                ["SelectType"] = selectionTypeNum,
                ["SpeciesTable"] = sqlTable,
                ["UserId"] = _userID,
                ["UseCentroids"] = useCentroids ? 1 : 0
            };

            FileFunctions.WriteLine("SQL spatial selection starting ...");

            // Run the procedure using ADO.NET.
            if (!await _sqlFunctions.ExecuteStoredProcedureAsync(storedProcedureName, parameters))
            {
                FileFunctions.WriteLine("Error executing stored procedure '" + storedProcedureName + "'.");
                return -1;
            }

            FileFunctions.WriteLine("SQL spatial selection complete.");

            // Check that the output feature class exists.
            if (!await _sqlFunctions.FeatureClassExistsAsync(sqlOutputTable))
            {
                FileFunctions.WriteLine($"SQL output table '{sqlOutputTable}' - not found.");
                return -1;
            }

            // Return the count of selected features.
            return await _sqlFunctions.GetFeaturesCountAsync(sqlOutputTable);
        }

        /// <summary>
        /// Perform the subset selection by executing a stored procedure in SQL Server.
        /// </summary>
        /// <param name="isSpatial">True if the result is spatial (feature class).</param>
        /// <param name="isSplit">True if results are split into point/poly layers.</param>
        /// <param name="schema">The schema of the output table.</param>
        /// <param name="tableName">The base name of the SQL table.</param>
        /// <param name="columnNames">The list of columns to include in the selection.</param>
        /// <param name="whereClause">The WHERE clause for filtering.</param>
        /// <param name="groupClause">The GROUP BY clause.</param>
        /// <param name="orderClause">The ORDER BY clause.</param>
        /// <param name="userID">The user ID to append to output tables.</param>
        /// <param name="checkOutputSize">Whether to validate maximum data size.</param>
        /// <returns>The task returns true if successful, false otherwise.</returns>
        internal async Task<bool> PerformSubsetSelectionAsync(bool isSpatial, bool isSplit, string schema, string tableName,
            string columnNames, string whereClause, string groupClause, string orderClause, string userID, bool checkOutputSize)
        {
            // Get the stored procedure name to perform the subset selection.
            string storedProcedureName = _subsetStoredProcedure;

            string targetTable = tableName + "_" + userID;

            // Escape single quotes in where clause to avoid SQL errors.
            whereClause ??= "";
            //whereClause = whereClause.Replace("'", "''");

            // Prepare parameters for the stored procedure.
            var parameters = new Dictionary<string, object>
            {
                ["Schema"] = schema,
                ["InputTable"] = targetTable,
                ["ColumnNames"] = columnNames,
                ["WhereClause"] = whereClause,
                ["GroupByClause"] = groupClause ?? "",
                ["OrderByClause"] = orderClause ?? "",
                ["Split"] = isSplit ? 1 : 0
            };

            // Initialize result counters.
            _pointCount = _polyCount = _tableCount = 0;
            long maxCount;
            long rowLength;

            // Construct output table names.
            string pointFC = $"{schema}.{targetTable}_point";
            string polyFC = $"{schema}.{targetTable}_poly";
            string flatTable = $"{schema}.{targetTable}_flat";

            FileFunctions.WriteLine("Performing selection ...");

            // Execute the stored procedure.
            if (!await _sqlFunctions.ExecuteStoredProcedureAsync(storedProcedureName, parameters))
            {
                FileFunctions.WriteLine("Error executing stored procedure '" + storedProcedureName + "'.");
                return false;
            }

            // Check if any output tables were created.
            bool success = isSpatial
                ? await _sqlFunctions.FeatureClassExistsAsync(pointFC) || await _sqlFunctions.FeatureClassExistsAsync(polyFC)
                : await _sqlFunctions.TableExistsAsync(flatTable);

            if (!success)
            {
                FileFunctions.WriteLine("No records to extract.");
                return true;
            }

            // If output is spatial, count records in point and polygon results.
            if (isSpatial)
            {
                // Count the number of rows in the point feature count.
                _pointCount = await _sqlFunctions.GetFeaturesCountAsync(pointFC);

                // Count the number of rows in the polygon feature count.
                _polyCount = await _sqlFunctions.GetFeaturesCountAsync(polyFC);

                // Set the maximum row count.
                maxCount = Math.Max(_pointCount, _polyCount);

                if (maxCount == 0)
                {
                    FileFunctions.WriteLine("No records returned.");
                    return true;
                }

                FileFunctions.WriteLine($"{_pointCount:n0} points to extract, {_polyCount:n0} polygons to extract.");

                // Calculate the total row length for the table.
                rowLength = _pointCount > 0
                    ? await _sqlFunctions.GetTableRowLengthAsync(pointFC)
                    : await _sqlFunctions.GetTableRowLengthAsync(polyFC);
            }
            else
            {
                // If output is non-spatial, count rows in flat table.
                _tableCount = await _sqlFunctions.GetTableRowLengthAsync(flatTable);
                maxCount = _tableCount;

                if (maxCount == 0)
                {
                    FileFunctions.WriteLine("No records returned.");
                    return true;
                }

                FileFunctions.WriteLine($"{_tableCount:n0} records to extract");
                FileFunctions.WriteLine("Data is not spatial");

                // Calculate the total row length for the table.
                rowLength = _tableCount > 0 ? await _sqlFunctions.GetTableRowLengthAsync(flatTable) : 0;
            }

            // Skip further checks if size validation is not required.
            if (!checkOutputSize)
                return true;

            // Check if the maximum record length will be exceeded
            if (rowLength > 4000)
            {
                FileFunctions.WriteLine("Error: Record length exceeds maximum of 4,000 bytes.");
                return false;
            }

            // Calculate estimated data size.
            long maxDataSize = ((rowLength * maxCount) / 1024) + 1;

            // Log the estimated size in appropriate units.
            string strDataSizeKb = $"{maxDataSize:n0}";
            string strDataSizeMb = $"{(double)maxDataSize / 1024:n2}";
            string strDataSizeGb = $"{(double)maxDataSize / (1024 * 1024):n2}";

            if (maxDataSize > 1024 * 1024)
                FileFunctions.WriteLine($"Maximum data size = {strDataSizeKb} Kb ({strDataSizeGb} Gb).");
            else if (maxDataSize > 1024)
                FileFunctions.WriteLine($"Maximum data size = {strDataSizeKb} Kb ({strDataSizeMb} Mb).");
            else
                FileFunctions.WriteLine($"Maximum data size = {strDataSizeKb} Kb.");

            // Check if the maximum data size will be exceeded.
            if (maxDataSize > 2 * 1024 * 1024)
            {
                FileFunctions.WriteLine("Error: Maximum data size exceeds 2 Gb.");
                return false;
            }

            return true;
        }

        /// <summary>
        /// Clear the temporary SQL spatial table by running a stored procedure.
        /// </summary>
        /// <param name="schema">Schema where the table resides (e.g., 'dbo').</param>
        /// <param name="tableName">Base name of the spatial table to clear.</param>
        /// <param name="userID">User ID appended to the table name.</param>
        /// <returns>The task returns true if successful, false otherwise.</returns>
        internal async Task<bool> ClearSpatialTableAsync(string schema, string tableName, string userID)
        {
            // Get the stored procedure used to clear spatial tables.
            string storedProcedureName = _clearSpatialStoredProcedure;

            // Build parameter dictionary for the procedure.
            var parameters = new Dictionary<string, object>
            {
                ["Schema"] = schema,
                ["SpeciesTable"] = tableName,
                ["Userid"] = userID
            };

            // Execute the procedure via ADO.NET.
            if (!await _sqlFunctions.ExecuteStoredProcedureAsync(storedProcedureName, parameters))
            {
                FileFunctions.WriteLine("Error executing stored procedure '" + storedProcedureName + "'.");
                return false;
            }

            return true;
        }

        internal async Task<bool> ClearMapTablesAsync(string outputTable, string outFile, bool deleteOutput)
        {
            // Remove the feature layer from the map.
            if (!await _mapFunctions.RemoveLayerAsync(outputTable))
            {
                FileFunctions.WriteLine("Error: Removing layer '" + outputTable + "' from map.");
                return false;
            }

            // If the output layer is not required (i.e. only exported as
            // text file).
            if (deleteOutput)
            {
                // Delete the feature class.
                if (!await ArcGISFunctions.DeleteFeatureClassAsync(outFile))
                {
                    FileFunctions.WriteLine("Error: Deleting output file '" + outFile + "'.");
                    return false;
                }
            }

            return true;
        }

        /// <summary>
        /// Trigger the required script to post-process the outputs for the
        /// current layer.
        /// Supports both VBScript (.vbs) and PowerShell (.ps1).
        /// </summary>
        /// <param name="macroName"></param>
        /// <param name="macroParm"></param>
        /// <param name="outPath"></param>
        /// <param name="outFile"></param>
        /// <returns>True if successful, false otherwise.</returns>
        public bool StartProcess(string macroName, string macroParm, string outPath, string outFile)
        {
            // Check the script file exists before starting.
            if (string.IsNullOrWhiteSpace(macroName) || !File.Exists(macroName))
            {
                FileFunctions.WriteLine($"Error: Script file '{macroName}' not found.");

                return false;
            }

            using Process scriptProc = new();

            try
            {
                // Set the common process parameters.
                scriptProc.StartInfo.WorkingDirectory = FileFunctions.GetDirectoryName(macroName);
                scriptProc.StartInfo.UseShellExecute = false;
                scriptProc.StartInfo.CreateNoWindow = true;

                // Determine the script type from the file extension.
                string extension = Path.GetExtension(macroName).ToLowerInvariant();

                switch (extension)
                {
                    case ".vbs":

                        // Configure the VBScript process.
                        scriptProc.StartInfo.FileName = Path.Combine(Environment.SystemDirectory,
                            "wscript.exe");
                        scriptProc.StartInfo.ArgumentList.Add("//B");
                        scriptProc.StartInfo.ArgumentList.Add("//Nologo");

                        break;

                    case ".ps1":

                        // Configure the PowerShell process.
                        scriptProc.StartInfo.FileName = Path.Combine(Environment.SystemDirectory,
                            @"WindowsPowerShell\v1.0\powershell.exe");
                        scriptProc.StartInfo.ArgumentList.Add("-NoLogo");
                        scriptProc.StartInfo.ArgumentList.Add("-NoProfile");
                        scriptProc.StartInfo.ArgumentList.Add("-NonInteractive");
                        scriptProc.StartInfo.ArgumentList.Add("-ExecutionPolicy");
                        scriptProc.StartInfo.ArgumentList.Add("Bypass");
                        scriptProc.StartInfo.ArgumentList.Add("-File");

                        break;

                    default:

                        FileFunctions.WriteLine("Error: Unsupported script type: " + extension);

                        return false;
                }

                // Add the script filename and common parameters.
                scriptProc.StartInfo.ArgumentList.Add(macroName);
                scriptProc.StartInfo.ArgumentList.Add(macroParm ?? string.Empty);
                scriptProc.StartInfo.ArgumentList.Add(outPath ?? string.Empty);
                scriptProc.StartInfo.ArgumentList.Add(outFile ?? string.Empty);
                scriptProc.StartInfo.ArgumentList.Add(_logFile ?? string.Empty);

                // Execute the script and wait for it to complete.
                scriptProc.Start();

                if (!scriptProc.WaitForExit(_scriptTimeoutMs))
                {
                    // Stop a hung script (and any child processes).
                    try
                    {
                        if (!scriptProc.HasExited)
                        {
                            scriptProc.Kill(true);

                            // Allow time for the process to terminate.
                            if (!scriptProc.WaitForExit(5000))
                            {
                                FileFunctions.WriteLine($"Error: Script '{macroName}' did not terminate.");

                                return false;
                            }
                        }

                        FileFunctions.WriteLine($"Error: Script '{macroName}' timed out after {_scriptTimeoutMs / 1000} seconds.");
                    }
                    catch (Exception ex)
                    {
                        FileFunctions.WriteLine($"Error: Unable to terminate timed-out script '{macroName}'. {ex.Message}");
                    }

                    return false;
                }

                // Check the script exit code.
                int exitcode = scriptProc.ExitCode;
                if (exitcode != 0)
                {
                    FileFunctions.WriteLine($"Error: Executing script '{macroName}'. Exit code: {exitcode}");

                    return false;
                }
            }
            catch (Exception ex)
            {
                FileFunctions.WriteLine($"Error: Executing script '{macroName}'. {ex.Message}");

                return false;
            }

            return true;
        }

        #endregion Methods

        #region PartnersListExpand Command

        private ICommand _partnersListExpandCommand;

        /// <summary>
        /// Create PartnersList Expand button command.
        /// </summary>
        /// <value></value>
        public ICommand PartnersListExpandCommand
        {
            get
            {
                if (_partnersListExpandCommand == null)
                {
                    Action<object> expandPartnerListAction = new(PartnersListExpandCommandClick);
                    _partnersListExpandCommand = new RelayCommand(expandPartnerListAction, param => true);
                }
                return _partnersListExpandCommand;
            }
        }

        /// <summary>
        /// Handles event when PartnersListExpand button is pressed.
        /// </summary>
        /// <param name="param"></param>
        private void PartnersListExpandCommandClick(object param)
        {
            if (!Double.IsFinite(_partnersListHeight))
                _partnersListHeight = 162;
            else
                _partnersListHeight = Double.NaN;

            OnPropertyChanged(nameof(PartnersListHeight));
            OnPropertyChanged(nameof(PartnersListExpandButtonContent));
        }

        #endregion PartnersListExpand Command

        #region SQLLayersListExpand Command

        private ICommand _sqlLayersListExpandCommand;

        /// <summary>
        /// Create SQLLayersList Expand button command.
        /// </summary>
        public ICommand SQLLayersListExpandCommand
        {
            get
            {
                if (_sqlLayersListExpandCommand == null)
                {
                    Action<object> expandSQLLayersListAction = new(SQLLayersListExpandCommandClick);
                    _sqlLayersListExpandCommand = new RelayCommand(expandSQLLayersListAction, param => true);
                }
                return _sqlLayersListExpandCommand;
            }
        }

        /// <summary>
        /// Handles event when SQLLayersListExpand button is pressed.
        /// </summary>
        /// <param name="param"></param>
        /// <remarks></remarks>
        private void SQLLayersListExpandCommandClick(object param)
        {
            if (!Double.IsFinite(_sqlLayersListHeight))
                _sqlLayersListHeight = 162;
            else
                _sqlLayersListHeight = Double.NaN;

            OnPropertyChanged(nameof(SQLLayersListHeight));
            OnPropertyChanged(nameof(SQLLayersListExpandButtonContent));
        }

        #endregion SQLLayersListExpand Command

        #region MapLayersListExpand Command

        private ICommand _mapLayersListExpandCommand;

        /// <summary>
        /// Create MapLayersList Expand button command.
        /// </summary>
        /// <value></value>
        public ICommand MapLayersListExpandCommand
        {
            get
            {
                if (_mapLayersListExpandCommand == null)
                {
                    Action<object> expandMapLayersListAction = new(MapLayersListExpandCommandClick);
                    _mapLayersListExpandCommand = new RelayCommand(expandMapLayersListAction, param => true);
                }
                return _mapLayersListExpandCommand;
            }
        }

        /// <summary>
        /// Handles event when MapLayersListExpand button is pressed.
        /// </summary>
        /// <param name="param"></param>
        private void MapLayersListExpandCommandClick(object param)
        {
            if (!Double.IsFinite(_mapLayersListHeight))
                _mapLayersListHeight = 162;
            else
                _mapLayersListHeight = Double.NaN;

            OnPropertyChanged(nameof(MapLayersListHeight));
            OnPropertyChanged(nameof(MapLayersListExpandButtonContent));
        }

        #endregion MapLayersListExpand Command

        #region SQL

        /// <summary>
        /// Get a list of the SQL table names from the SQL Server.
        /// </summary>
        /// <returns>The task performing the asynchronous operation.</returns>
        public async Task GetSQLTableNamesAsync()
        {
            // Get the full list of feature classes and tables from SQL Server.
            if (!await _sqlFunctions.GetTableNamesAsync(_defaultSchema + "." + _objectsTable))
                ShowMessage("Error: Unable to get table names.", MessageType.Warning);

            // If no tables were found.
            if (_sqlFunctions.TableNames.Count == 0)
            {
                // Clear the tables list.
                _sqlTableNames = [];

                return;
            }

            // Get the list of tables returned from SQL Server.
            List<string> tabList = _sqlFunctions.TableNames;

            // Get the include and exclude wildcard settings.
            string includeWC = _includeWildcard;
            string excludeWC = _excludeWildcard;

            // Filter the SQL table names and add them to a list.
            List<string> filteredTableList = FilterTableNames(tabList, _defaultSchema, includeWC, excludeWC, false);

            // Set the tables list in sort order.
            _sqlTableNames = [.. filteredTableList.OrderBy(t => t)];
        }

        /// <summary>
        /// Filter the list of the table names base on the include and exclude wildcard criteria.
        /// </summary>
        /// <param name="inputNames"></param>
        /// <param name="schema"></param>
        /// <param name="includeWildcard"></param>
        /// <param name="excludeWildcard"></param>
        /// <param name="includeFullName"></param>
        /// <returns>A list of filtered table names.</returns>
        internal static List<string> FilterTableNames(List<string> inputNames, string schema, string includeWildcard, string excludeWildcard,
                              bool includeFullName = false)
        {
            // Define the wildcards as case insensitive
            Wildcard theInclude = new(includeWildcard, schema, RegexOptions.IgnoreCase);
            Wildcard theExclude = new(excludeWildcard, schema, RegexOptions.IgnoreCase);

            List<string> theStringList = [];

            foreach (string inName in inputNames)
            {
                string tableName = inName;
                // Does the name conform to the includeWildcard?
                if (theInclude.IsMatch(tableName))
                {
                    if (!theExclude.IsMatch(tableName))
                    {
                        if (includeFullName)
                        {
                            theStringList.Add(tableName);
                        }
                        else
                        {
                            tableName = tableName.Split('.')[1];
                            theStringList.Add(tableName);
                        }
                    }
                }
            }

            return theStringList;
        }

        /// <summary>
        /// Check if the table contains a spatial column in the columns text.
        /// </summary>
        /// <param name="tableName"></param>
        /// <param name="columnsText"></param>
        /// <returns>The task returns the name of the geometry column if found, null otherwise.</returns>
        internal async Task<string> IsSQLTableSpatialAsync(string tableName, string columnsText)
        {
            string[] geometryFields = ["SP_GEOMETRY", "Shape"]; // Expand as required.

            // Get the list of field names in the selected table.
            List<string> fieldsList = await _sqlFunctions.GetFieldNamesListAsync(tableName);

            // Loop through the geometry fields looking for a match.
            foreach (string geomField in geometryFields)
            {
                // If the columns text contains the geometry field.
                if (columnsText.Contains(geomField, StringComparison.OrdinalIgnoreCase))
                {
                    return geomField;
                }
                // If "*" is used check for the existence of the geometry field in the table.
                else if (columnsText.Equals("*", StringComparison.OrdinalIgnoreCase))
                {
                    foreach (string fieldName in fieldsList)
                    {
                        // If the column text contains the geometry field.
                        if (fieldName.Equals(geomField, StringComparison.OrdinalIgnoreCase))
                            return geomField;
                    }
                }
            }

            // No geometry column found.
            return null;
        }

        #endregion SQL

        #region Debugging Aides

        /// <summary>
        /// Warns the developer if this object does not have
        /// a public property with the specified name. This
        /// method does not exist in a Release build.
        /// </summary>
        [Conditional("DEBUG")]
        [DebuggerStepThrough]
        public void VerifyPropertyName(string propertyName)
        {
            // Verify that the property name matches a real,
            // public, instance property on this object.
            if (TypeDescriptor.GetProperties(this)[propertyName] == null)
            {
                string msg = "Invalid property name: " + propertyName;

                if (ThrowOnInvalidPropertyName)
                    throw new(msg);
                else
                    Debug.Fail(msg);
            }
        }

        /// <summary>
        /// Returns whether an exception is thrown, or if a Debug.Fail() is used
        /// when an invalid property name is passed to the VerifyPropertyName method.
        /// The default value is false, but subclasses used by unit tests might
        /// override this property's getter to return true.
        /// </summary>
        protected virtual bool ThrowOnInvalidPropertyName { get; private set; }

        #endregion Debugging Aides

        #region INotifyPropertyChanged Members

        /// <summary>
        /// Raised when a property on this object has a new value.
        /// </summary>
        public new event PropertyChangedEventHandler PropertyChanged;

        /// <summary>
        /// Raises this object's PropertyChanged event.
        /// </summary>
        /// <param name="propertyName">The property that has a new value.</param>
        internal virtual void OnPropertyChanged(string propertyName)
        {
            VerifyPropertyName(propertyName);

            PropertyChangedEventHandler handler = PropertyChanged;
            if (handler != null)
            {
                PropertyChangedEventArgs e = new(propertyName);
                handler(this, e);
            }
        }

        #endregion INotifyPropertyChanged Members
    }
}