# -*- coding: utf-8 -*-
"""Revit File Checker - health check for one .rvt file or a folder of them.
Results show in the output window and can be exported to Excel."""
from __future__ import unicode_literals

import os
import re
import zipfile

from pyrevit import DB, HOST_APP, forms, script
from System import Action
from System.Collections.Generic import HashSet
from System.Windows import Thickness, VerticalAlignment, Visibility
from System.Windows.Controls import Button, Orientation, StackPanel, TextBlock
from System.Windows.Input import Cursors
from System.Windows.Media import Brushes
from System.Windows.Threading import DispatcherPriority

# A model with this many modelled elements or fewer is flagged as blank
BLANK_THRESHOLD = 20

EXCLUDED_NAMES = [
    "OST_ProjectInformation", "OST_Levels", "OST_Grids", "OST_Cameras",
    "OST_SectionBox", "OST_Views", "OST_Sheets", "OST_IOSModelGroups",
    "OST_ProjectBasePoint", "OST_SharedBasePoint", "OST_Site",
    "OST_Materials", "OST_Lines", "OST_SketchLines",
    "OST_RoomSeparationLines", "OST_AreaSchemeLines", "OST_CLines",
    "OST_ReferencePoints", "OST_VolumeOfInterest",
]
EXCLUDED_CATS = set(int(getattr(DB.BuiltInCategory, n)) for n in EXCLUDED_NAMES)

COLUMNS = [
    ("file", "File"),
    ("blank", "Blank / almost empty"),
    ("elements", "Model elements"),
    ("sheets", "Sheets"),
    ("purgeable", "Purgeable elements"),
    ("groups", "Model groups"),
    ("templates", "Unused view templates"),
    ("filters", "Unused filters"),
    ("views3d", "3D views"),
    ("links", "Links"),
    ("warnings", "Warnings"),
    ("model_errors", "Errors"),
]


def id_value(element_id):
    """ElementId number on both old (IntegerValue) and new (Value) Revit."""
    if hasattr(element_id, "Value"):
        return element_id.Value
    return element_id.IntegerValue


# ---------------------------------------------------------------- checks
def count_model_elements(doc):
    count = 0
    for el in DB.FilteredElementCollector(doc).WhereElementIsNotElementType():
        try:
            cat = el.Category
            if (cat is not None
                    and cat.CategoryType == DB.CategoryType.Model
                    and id_value(cat.Id) not in EXCLUDED_CATS
                    and el.get_BoundingBox(None) is not None):
                count += 1
        except Exception:
            pass
    return count


def get_sheet_names(doc):
    sheets = DB.FilteredElementCollector(doc).OfClass(DB.ViewSheet)
    return ["{} - {}".format(s.SheetNumber, s.Name)
            for s in sheets if not s.IsPlaceholder]


def count_purgeable(doc):
    # Revit 2024 and newer only
    return len(doc.GetUnusedElements(HashSet[DB.ElementId]()))


def count_model_groups(doc):
    return (DB.FilteredElementCollector(doc)
            .OfCategory(DB.BuiltInCategory.OST_IOSModelGroups)
            .WhereElementIsNotElementType()
            .GetElementCount())


def all_views(doc):
    return list(DB.FilteredElementCollector(doc).OfClass(DB.View))


def count_unused_templates(views):
    used = set(id_value(v.ViewTemplateId) for v in views if not v.IsTemplate)
    return len([v for v in views
                if v.IsTemplate and id_value(v.Id) not in used])


def count_unused_filters(doc, views):
    used = set()
    for view in views:
        try:
            for filter_id in view.GetFilters():
                used.add(id_value(filter_id))
        except Exception:
            pass  # this view type does not support filters
    filters = DB.FilteredElementCollector(doc).OfClass(DB.ParameterFilterElement)
    return len([f for f in filters if id_value(f.Id) not in used])


def get_3d_view_names(views):
    return [v.Name for v in views
            if isinstance(v, DB.View3D) and not v.IsTemplate]


def count_warnings(doc):
    """Returns (warnings, errors) as stored in the model's warning list."""
    warnings = 0
    errors = 0
    for message in doc.GetWarnings():
        if message.GetSeverity() == DB.FailureSeverity.Warning:
            warnings += 1
        else:
            errors += 1
    return warnings, errors


def link_status_text(doc, link_type):
    """Loaded or Unloaded, as the model records it (no search for the file)."""
    if isinstance(link_type, DB.RevitLinkType):
        try:
            return ("Loaded" if DB.RevitLinkType.IsLoaded(doc, link_type.Id)
                    else "Unloaded")
        except Exception:
            pass  # fall back to the status below
    try:
        status = link_type.GetLinkedFileStatus()
    except AttributeError:  # CAD links: ask the external file reference
        status = external_reference(doc, link_type).GetLinkedFileStatus()
    return "Loaded" if "{}".format(status) == "Loaded" else "Unloaded"


def external_reference(doc, link_type):
    try:
        return DB.ExternalFileUtils.GetExternalFileReference(doc, link_type.Id)
    except Exception:
        return link_type.GetExternalFileReference()


def link_details(doc, link_type, with_path):
    """Attachment or Overlay and, for loaded links, Absolute or Relative path."""
    parts = []
    if isinstance(link_type, DB.RevitLinkType):  # CAD links have no such setting
        try:
            kind = "{}".format(link_type.AttachmentType)
            parts.append("Overlay" if kind == "Overlay" else "Attachment")
        except Exception:
            parts.append("Attachment type unknown")
    if not with_path:
        return parts
    try:
        path_type = "{}".format(external_reference(doc, link_type).PathType)
        parts.append({"Absolute": "Absolute path",
                      "Relative": "Relative path"}.get(path_type, path_type + " path"))
    except Exception:
        parts.append("Path type unknown")
    return parts


def element_name(element):
    """Element name. Link types in IronPython can refuse .Name directly."""
    try:
        return element.Name
    except Exception:
        return DB.Element.Name.GetValue(element)


def get_links(doc):
    """Returns (revit_links, cad_links) as 'Name (Status ...)' lines."""
    groups = []
    for link_class in (DB.RevitLinkType, DB.CADLinkType):
        entries = []
        for link_type in DB.FilteredElementCollector(doc).OfClass(link_class):
            try:
                name = element_name(link_type)
            except Exception:
                name = "Link {}".format(id_value(link_type.Id))
            try:
                status = link_status_text(doc, link_type)
                # e.g. Loaded | Attachment | Relative path, or Unloaded | Overlay
                status = " | ".join([status] + link_details(
                    doc, link_type, status == "Loaded"))
            except Exception:
                status = "Status unknown"
            entries.append("{} ({})".format(name, status))
        groups.append(sorted(entries, key=lambda text: text.lower()))
    return groups[0], groups[1]


def run_checks(doc, result):
    """Fill in result. One failed check does not stop the others."""
    errors = []

    def attempt(label, func):
        try:
            return func()
        except Exception as ex:
            errors.append("{}: {}".format(label, ex))
            return None

    elements = attempt("Blank check", lambda: count_model_elements(doc))
    if elements is not None:
        result["elements"] = elements
        result["blank"] = "YES" if elements <= BLANK_THRESHOLD else "No"

    sheets = attempt("Sheets", lambda: get_sheet_names(doc))
    if sheets is not None:
        result["sheets"] = len(sheets)
        result["sheet_names"] = sheets

    result["purgeable"] = attempt("Purgeable", lambda: count_purgeable(doc))
    result["groups"] = attempt("Model groups", lambda: count_model_groups(doc))

    views = attempt("Views", lambda: all_views(doc))
    if views is not None:
        result["templates"] = attempt(
            "View templates", lambda: count_unused_templates(views))
        result["filters"] = attempt(
            "Filters", lambda: count_unused_filters(doc, views))
        names = attempt("3D views", lambda: get_3d_view_names(views))
        if names is not None:
            result["views3d"] = len(names)
            result["view_names"] = names

    links = attempt("Links", lambda: get_links(doc))
    if links is not None:
        result["links"] = len(links[0]) + len(links[1])
        result["link_names"], result["cad_link_names"] = links

    counts = attempt("Warnings", lambda: count_warnings(doc))
    if counts is not None:
        result["warnings"], result["model_errors"] = counts

    result["error"] = "; ".join(errors)


# ---------------------------------------------------------------- files
def normal_path(path):
    return os.path.normcase(os.path.normpath(path))


def find_open_document(path):
    for doc in HOST_APP.app.Documents:
        if doc.PathName and normal_path(doc.PathName) == normal_path(path):
            return doc
    return None


def check_file(path):
    result = {"file": os.path.basename(path),
              "folder": os.path.dirname(path),
              "sheet_names": [], "view_names": [], "link_names": [], "cad_link_names": []}
    doc = None
    opened_here = False
    try:
        # A file that is already open is read as it is and left open
        doc = find_open_document(path)
        if doc is None:
            options = DB.OpenOptions()
            options.DetachFromCentralOption = \
                DB.DetachFromCentralOption.DetachAndPreserveWorksets
            options.Audit = False
            model_path = DB.ModelPathUtils.ConvertUserVisiblePathToModelPath(path)
            doc = HOST_APP.app.OpenDocumentFile(model_path, options)
            opened_here = True
        run_checks(doc, result)
    except Exception as ex:
        result["error"] = "Open error: {}".format(ex)
    finally:
        if opened_here and doc is not None and doc.IsValidObject:
            doc.Close(False)  # never save
    return result


APP_VERSION = "v1.0"

DIALOG_XAML = """
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Revit File Checker" Width="640" SizeToContent="Height"
        WindowStartupLocation="CenterScreen" ResizeMode="NoResize"
        WindowStyle="None" AllowsTransparency="True" Background="Transparent"
        ShowInTaskbar="False" FontFamily="Segoe UI" FontSize="14"
        Closing="window_closing">
  <Window.Resources>
    <Style x:Key="SecondaryButton" TargetType="Button">
      <Setter Property="Background" Value="#F3F4F6"/>
      <Setter Property="Foreground" Value="#111827"/>
      <Setter Property="BorderBrush" Value="#D1D5DB"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="18,8"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="bd" CornerRadius="8" Background="{TemplateBinding Background}"
                    BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}"
                    Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="bd" Property="Background" Value="#E5E7EB"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="bd" Property="Opacity" Value="0.5"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="PrimaryButton" TargetType="Button">
      <Setter Property="Background" Value="#2563EB"/>
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Padding" Value="20,8"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="bd" CornerRadius="8" Background="{TemplateBinding Background}"
                    Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="bd" Property="Background" Value="#1D4ED8"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="bd" Property="Opacity" Value="0.45"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="IconButton" TargetType="Button">
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="Foreground" Value="#6B7280"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border Background="Transparent" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
      <Style.Triggers>
        <Trigger Property="IsMouseOver" Value="True">
          <Setter Property="Foreground" Value="#DC2626"/>
        </Trigger>
      </Style.Triggers>
    </Style>
    <Style x:Key="ToggleSwitch" TargetType="CheckBox">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="CheckBox">
            <StackPanel Orientation="Horizontal" Background="Transparent">
              <Grid Width="42" Height="24">
                <Border x:Name="track" CornerRadius="12" Background="#CBD5E1"/>
                <Ellipse x:Name="thumb" Width="18" Height="18" Fill="White"
                         HorizontalAlignment="Left" Margin="3,0,0,0"/>
              </Grid>
              <ContentPresenter Margin="12,0,0,0" VerticalAlignment="Center"/>
            </StackPanel>
            <ControlTemplate.Triggers>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="track" Property="Background" Value="#2563EB"/>
                <Setter TargetName="thumb" Property="HorizontalAlignment" Value="Right"/>
                <Setter TargetName="thumb" Property="Margin" Value="0,0,3,0"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="RoundProgress" TargetType="ProgressBar">
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ProgressBar">
            <Grid>
              <Border x:Name="PART_Track" CornerRadius="4" Background="#E5E7EB"/>
              <Border x:Name="PART_Indicator" CornerRadius="4"
                      HorizontalAlignment="Left" Background="#2563EB"/>
            </Grid>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>

  <Border Margin="18" CornerRadius="14" Background="White"
          BorderBrush="#D9DDE3" BorderThickness="1">
    <Border.Effect>
      <DropShadowEffect BlurRadius="18" ShadowDepth="2" Opacity="0.25"/>
    </Border.Effect>
    <Grid>
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
      </Grid.RowDefinitions>

      <!-- Title bar -->
      <Border Grid.Row="0" CornerRadius="14,14,0,0" Background="#F5F6F8"
              BorderBrush="#E5E7EB" BorderThickness="0,0,0,1"
              MouseLeftButtonDown="header_drag">
        <Grid Margin="20,14,12,14">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <Path Data="M12,2 L21,7 L21,17 L12,22 L3,17 L3,7 Z M3,7 L12,12 L21,7 M12,12 L12,22"
                Stroke="#1F2937" StrokeThickness="1.6" StrokeLineJoin="Round"
                Width="24" Height="24" Stretch="Uniform"/>
          <StackPanel Grid.Column="1" Orientation="Horizontal" Margin="12,0,0,0"
                      VerticalAlignment="Center">
            <TextBlock Text="Revit File Checker" FontSize="18"
                       FontWeight="SemiBold" Foreground="#111827"/>
            <TextBlock x:Name="txtVersion" FontSize="13" Foreground="#6B7280"
                       Margin="10,3,0,0" VerticalAlignment="Center"/>
          </StackPanel>
          <Button Grid.Column="2" Content="&#x2715;" FontSize="14"
                  Style="{StaticResource IconButton}" Padding="12,6"
                  ToolTip="Close" Click="close_click"/>
        </Grid>
      </Border>

      <!-- Body -->
      <Grid Grid.Row="1" Margin="26,22,26,24">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <TextBlock Grid.Row="0" Text="Select Models to Check" FontSize="16"
                   FontWeight="SemiBold" Foreground="#111827"/>

        <Grid x:Name="gridSource" Grid.Row="1" Margin="0,12,0,0">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <Border CornerRadius="8" BorderBrush="#D1D5DB" BorderThickness="1"
                  Background="White">
            <Grid>
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="Auto"/>
                <ColumnDefinition Width="*"/>
              </Grid.ColumnDefinitions>
              <Path Data="M6,2 H14 L19,7 V21 H6 Z M14,2 V7 H19" Stroke="#6B7280"
                    StrokeThickness="1.4" StrokeLineJoin="Round" Width="18"
                    Height="18" Stretch="Uniform" Margin="12,0,0,0"/>
              <TextBox x:Name="txtPath" Grid.Column="1" IsReadOnly="True"
                       BorderThickness="0" Background="Transparent"
                       Padding="8,9" VerticalContentAlignment="Center"
                       Foreground="#111827"/>
              <TextBlock x:Name="hintPath" Grid.Column="1" Text="Select models..."
                         Foreground="#9CA3AF" Margin="13,0,0,0"
                         VerticalAlignment="Center" IsHitTestVisible="False"/>
            </Grid>
          </Border>
          <Button Grid.Column="1" Content="Browse..." Margin="10,0,0,0"
                  Style="{StaticResource SecondaryButton}" Click="browse_click"/>
        </Grid>

        <Border x:Name="pnlSelected" Grid.Row="2" Margin="0,8,0,0"
                Visibility="Collapsed">
          <ScrollViewer MaxHeight="96" VerticalScrollBarVisibility="Auto">
            <StackPanel x:Name="lstSelected"/>
          </ScrollViewer>
        </Border>

        <CheckBox x:Name="chkExcel" Grid.Row="3" Content="Export results to Excel"
                  IsChecked="True" Margin="0,22,0,0"
                  Style="{StaticResource ToggleSwitch}"
                  Checked="excel_toggled" Unchecked="excel_toggled"/>

        <Grid x:Name="gridExcel" Grid.Row="4" Margin="0,12,0,0">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <Border CornerRadius="8" BorderBrush="#D1D5DB" BorderThickness="1"
                  Background="White">
            <Grid>
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="Auto"/>
                <ColumnDefinition Width="*"/>
              </Grid.ColumnDefinitions>
              <Path Data="M3,6 H10 L12,8 H21 V19 H3 Z" Stroke="#6B7280"
                    StrokeThickness="1.4" StrokeLineJoin="Round" Width="18"
                    Height="18" Stretch="Uniform" Margin="12,0,0,0"/>
              <TextBox x:Name="txtExcel" Grid.Column="1" IsReadOnly="True"
                       BorderThickness="0" Background="Transparent"
                       Padding="8,9" VerticalContentAlignment="Center"
                       Foreground="#111827"/>
              <TextBlock x:Name="hintExcel" Grid.Column="1"
                         Text="Select destination path..." Foreground="#9CA3AF"
                         Margin="13,0,0,0" VerticalAlignment="Center"
                         IsHitTestVisible="False"/>
            </Grid>
          </Border>
          <Button x:Name="btnExcel" Grid.Column="1" Content="Save as..."
                  Margin="10,0,0,0" Style="{StaticResource SecondaryButton}"
                  Click="excel_click"/>
        </Grid>

        <StackPanel x:Name="pnlProgress" Grid.Row="5" Margin="0,22,0,0"
                    Visibility="Hidden">
          <Grid Margin="0,0,0,8">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBlock x:Name="txtStatus" Foreground="#111827"
                       TextTrimming="CharacterEllipsis"/>
            <TextBlock x:Name="txtPercent" Grid.Column="1" Foreground="#6B7280"
                       Margin="12,0,0,0"/>
          </Grid>
          <ProgressBar x:Name="pbar" Height="8" Minimum="0" Maximum="1"
                       Value="0" Style="{StaticResource RoundProgress}"/>
        </StackPanel>

        <StackPanel Grid.Row="6" Orientation="Horizontal"
                    HorizontalAlignment="Right" Margin="0,22,0,0">
          <Button x:Name="btnCancel" Content="Cancel" IsCancel="True"
                  Margin="0,0,10,0" Style="{StaticResource SecondaryButton}"
                  Click="cancel_click"/>
          <Button x:Name="btnRun" Content="Run check" IsDefault="True"
                  IsEnabled="False" Style="{StaticResource PrimaryButton}"
                  Click="run_click"/>
        </StackPanel>
      </Grid>
    </Grid>
  </Border>
</Window>
"""


def refresh_ui(window):
    """Let the window repaint while Revit is busy between files."""
    window.Dispatcher.Invoke(Action(lambda: None), DispatcherPriority.Background)


class CheckerDialog(forms.WPFWindow):
    """Pick one or more models, choose the Excel file, run with a progress bar."""

    def __init__(self):
        forms.WPFWindow.__init__(self, DIALOG_XAML, literal_string=True)
        self.files = []
        self.excel_path = None
        self.running = False
        self.cancelled = False
        self.results = []
        self.excel_wanted = False
        self.txtVersion.Text = APP_VERSION

    def update_hints(self):
        """Grey placeholder text while a box is empty."""
        for box, hint in ((self.txtPath, self.hintPath),
                          (self.txtExcel, self.hintExcel)):
            hint.Visibility = (Visibility.Collapsed if box.Text
                               else Visibility.Visible)

    def update_run_button(self):
        self.btnRun.IsEnabled = bool(self.files)

    def header_drag(self, sender, args):
        try:
            self.DragMove()
        except Exception:
            pass

    def close_click(self, sender, args):
        self.Close()

    def excel_toggled(self, sender, args):
        if self.IsLoaded:
            self.gridExcel.IsEnabled = bool(self.chkExcel.IsChecked)
            self.gridExcel.Opacity = 1.0 if self.chkExcel.IsChecked else 0.5
            self.update_run_button()

    def browse_click(self, sender, args):
        picked = forms.pick_file(file_ext="rvt", multi_file=True)
        if picked:
            known = set(os.path.normcase(path) for path in self.files)
            for path in picked:  # add to the selection, never replace it
                if os.path.normcase(path) not in known:
                    self.files.append(path)
                    known.add(os.path.normcase(path))
        self.refresh_selected()

    def remove_click(self, sender, args):
        if sender.Tag in self.files:
            self.files.remove(sender.Tag)
        self.refresh_selected()

    def make_row(self, path):
        """One selected model: small grey name with a small red x."""
        row = StackPanel()
        row.Orientation = Orientation.Horizontal

        label = TextBlock()
        label.Text = os.path.basename(path)
        label.ToolTip = path
        label.FontSize = 11
        label.Foreground = Brushes.DimGray
        label.VerticalAlignment = VerticalAlignment.Center

        remove = Button()
        remove.Content = "\u00d7"
        remove.ToolTip = "Remove from selection"
        remove.FontSize = 12
        remove.Padding = Thickness(5, 0, 5, 0)
        remove.Margin = Thickness(4, 0, 0, 0)
        remove.BorderThickness = Thickness(0)
        remove.Background = Brushes.Transparent
        remove.Foreground = Brushes.Firebrick
        remove.Cursor = Cursors.Hand
        remove.Tag = path
        remove.Click += self.remove_click

        row.Children.Add(label)
        row.Children.Add(remove)
        return row

    def refresh_selected(self):
        """Rebuild the list of selected models, each with a small x."""
        self.lstSelected.Children.Clear()
        for path in self.files:
            self.lstSelected.Children.Add(self.make_row(path))

        if not self.files:
            self.txtPath.Text = ""
        elif len(self.files) == 1:
            self.txtPath.Text = self.files[0]
        else:
            self.txtPath.Text = "{} models selected".format(len(self.files))
        self.pnlSelected.Visibility = (
            Visibility.Visible if self.files else Visibility.Collapsed)
        self.update_hints()
        self.update_run_button()

    def choose_excel_path(self):
        picked = forms.save_file(file_ext="xlsx", default_name="Revit file check")
        if picked:
            if not picked.lower().endswith(".xlsx"):
                picked += ".xlsx"
            self.excel_path = picked
            self.txtExcel.Text = picked
            self.update_hints()
        return bool(picked)

    def excel_click(self, sender, args):
        self.choose_excel_path()

    def cancel_click(self, sender, args):
        if self.running:
            self.cancelled = True
            self.btnCancel.IsEnabled = False
            self.txtStatus.Text = "Cancelling after the current model..."
        else:
            self.Close()

    def window_closing(self, sender, args):
        if self.running:  # X pressed mid-run: stop after the current model
            args.Cancel = True
            self.cancelled = True
            self.btnCancel.IsEnabled = False
            self.txtStatus.Text = "Cancelling after the current model..."

    def set_progress(self, done, total, text):
        self.txtStatus.Text = text
        self.txtPercent.Text = "{}%".format(int(100.0 * done / total))
        self.pbar.Value = done
        refresh_ui(self)

    def run_click(self, sender, args):
        files = self.files
        # Exporting but no file chosen yet: ask now, before the check starts
        if self.chkExcel.IsChecked and not self.excel_path:
            if not self.choose_excel_path():
                return

        self.excel_wanted = bool(self.chkExcel.IsChecked)
        for control in (self.gridSource, self.pnlSelected, self.chkExcel,
                        self.gridExcel, self.btnRun):
            control.IsEnabled = False
        self.pnlProgress.Visibility = Visibility.Visible
        self.pbar.Maximum = len(files)
        self.running = True

        for index, path in enumerate(files):
            if self.cancelled:
                break
            self.set_progress(index, len(files), "Checking {} of {}: {}".format(
                index + 1, len(files), os.path.basename(path)))
            self.results.append(check_file(path))
            self.set_progress(index + 1, len(files), "Checking {} of {}: {}".format(
                index + 1, len(files), os.path.basename(path)))

        self.running = False
        self.Close()


def ask_user():
    """Runs the dialog. Returns (results, excel_path or None)."""
    dialog = CheckerDialog()
    dialog.show_dialog()
    excel_path = dialog.excel_path if dialog.excel_wanted else None
    return dialog.results, excel_path


# ---------------------------------------------------------------- report
def cell_text(value):
    return "-" if value is None or value == "" else "{}".format(value)


def escape(value):
    return (cell_text(value).replace("&", "&amp;")
            .replace("<", "&lt;").replace(">", "&gt;"))


FONT = "font-family:Segoe UI,Arial,sans-serif; "
CELL = FONT + "border:1px solid #cfcfcf; padding:5px 8px; font-size:12px; "
NAVY = "#2d3e50"
# These columns turn red when their number is above zero
RED_KEYS = ("purgeable", "templates", "filters", "warnings")


def show_report(output, results):
    output.print_html(
        "<h1 style=\"{}font-size:24px; font-weight:600; color:{}; "
        "margin:0 0 16px 0\">Revit File Checker</h1>".format(FONT, NAVY))

    head = "".join(
        "<th style='{}background:{}; color:#fff; font-weight:600; "
        "text-align:center; vertical-align:middle'>{}</th>".format(CELL, NAVY, title)
        for _, title in COLUMNS)
    rows = ""
    for index, r in enumerate(results):
        fill = "background:#f2f2f2; " if index % 2 else ""
        cells = ""
        for key, _ in COLUMNS:
            value = r.get(key)
            align = "left" if key == "file" else "center"
            one_line = "white-space:nowrap; " if key == "file" else ""
            red = ""
            if (key in RED_KEYS and isinstance(value, int)
                    and not isinstance(value, bool) and value > 0):
                red = "color:#c0392b; font-weight:600; "
            cells += ("<td style='{}{}{}{}text-align:{}; vertical-align:middle'>{}</td>"
                      .format(CELL, fill, red, one_line, align, escape(value)))
        rows += "<tr>{}</tr>".format(cells)
    output.print_html(
        "<table style='border-collapse:collapse; border:1px solid #cfcfcf'>"
        "<tr>{}</tr>{}</table>".format(head, rows))

    toggle = ("var l=this.nextElementSibling;"
              "var open=l.style.display=='none';"
              "l.style.display=open?'block':'none';"
              "this.getElementsByTagName('span')[0].innerHTML="
              "open?'&#9660;':'&#9654;';")
    group = ("border:1px solid #cfcfcf; border-radius:8px; "
             "padding:9px 14px; margin-top:12px; ")
    for r in results:
        sections = ""
        for title, key in (("Sheets", "sheet_names"),
                           ("3D views", "view_names"),
                           ("Revit links", "link_names"),
                           ("CAD links", "cad_link_names")):
            items = r[key]
            if not items:
                sections += ("<div style='{}{}font-weight:600'>{} (0)</div>"
                             .format(group, FONT, title))
                continue
            sections += (
                "<div style='{}{}'>"
                "<div onclick=\"{}\" style='cursor:pointer; font-weight:600'>"
                "<span>&#9654;</span> {} ({})</div>"
                "<ul style='display:none; margin:6px 0 0 0'>{}</ul></div>".format(
                    group, FONT, toggle, title, len(items),
                    "".join("<li style='font-weight:400'>{}</li>".format(escape(n))
                            for n in items)))
        if r.get("error"):
            sections = ("<p style='color:#c0392b'><b>Could not check "
                        "everything:</b> {}</p>".format(escape(r["error"]))
                        + sections)
        output.print_html(
            "<div style='{}border:2px solid {}; padding:14px 20px 18px; "
            "margin:18px 0 0 0'>"
            "<div style='display:table; width:100%'>"
            "<div style='display:table-cell; width:1%; white-space:nowrap; "
            "vertical-align:top'><span style='display:inline-block; "
            "padding:4px 10px; background:#e5e7eb; font-size:13px; "
            "font-weight:600; color:{}'>{}</span></div>"
            "<div style='display:table-cell; vertical-align:top; "
            "padding:6px 0 0 12px; font-size:12px; color:#6b7280'>{}</div>"
            "</div>{}</div>".format(
                FONT, NAVY, NAVY, escape(r["file"]),
                # long paths wrap after a backslash, lined up under the path
                escape(r.get("folder")).replace("\\", "\\<wbr>")
                if r.get("folder") else "", sections))


XML_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f]")


def xml_text(value):
    text = XML_BAD.sub("", "{}".format(value))
    return (text.replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def column_letter(index):
    letters = ""
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def sheet_xml(rows):
    """One worksheet: bold header row, frozen, filtered, auto column width."""
    widths = [8] * len(rows[0])
    body = []
    for r_index, row in enumerate(rows):
        cells = []
        for c_index, value in enumerate(row):
            ref = "{}{}".format(column_letter(c_index), r_index + 1)
            if value is None or value == "":
                continue
            text = "{}".format(value)
            widths[c_index] = max(widths[c_index], min(len(text) + 2, 60))
            if r_index == 0:
                style = ' s="1"'
            elif text == "YES":
                style = ' s="2"'
            else:
                style = ""
            if isinstance(value, int) and not isinstance(value, bool):
                cells.append('<c r="{}"{}><v>{}</v></c>'.format(ref, style, value))
            else:
                cells.append('<c r="{}"{} t="inlineStr"><is><t>{}</t></is></c>'
                             .format(ref, style, xml_text(text)))
        body.append('<row r="{}">{}</row>'.format(r_index + 1, "".join(cells)))
    cols = "".join('<col min="{0}" max="{0}" width="{1}" customWidth="1"/>'
                   .format(i + 1, w) for i, w in enumerate(widths))
    last = "{}{}".format(column_letter(len(widths) - 1), len(rows))
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" '
        'topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView>'
        '</sheetViews><cols>{}</cols><sheetData>{}</sheetData>'
        '<autoFilter ref="A1:{}"/></worksheet>'.format(cols, "".join(body), last))


STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
    '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>'
    '<fills count="4"><fill><patternFill patternType="none"/></fill>'
    '<fill><patternFill patternType="gray125"/></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FF2D3E50"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFF8CBAD"/></patternFill></fill></fills>'
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="3">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
    '<xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/>'
    '</cellXfs></styleSheet>')


def write_xlsx(path, sheets):
    """Write a plain .xlsx (no Excel needed). sheets = [(name, rows), ...]"""
    n = len(sheets)
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        + "".join('<Override PartName="/xl/worksheets/sheet{}.xml" ContentType='
                  '"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                  .format(i + 1) for i in range(n))
        + '</Types>')
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>')
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
        + "".join('<sheet name="{}" sheetId="{}" r:id="rId{}"/>'
                  .format(xml_text(name), i + 1, i + 1)
                  for i, (name, _) in enumerate(sheets))
        + '</sheets></workbook>')
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join('<Relationship Id="rId{}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{}.xml"/>'
                  .format(i + 1, i + 1) for i in range(n))
        + '<Relationship Id="rId{}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
          .format(n + 1)
        + '</Relationships>')

    archive = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED)
    try:
        parts = [("[Content_Types].xml", content_types),
                 ("_rels/.rels", root_rels),
                 ("xl/workbook.xml", workbook),
                 ("xl/_rels/workbook.xml.rels", workbook_rels),
                 ("xl/styles.xml", STYLES_XML)]
        for i, (_, rows) in enumerate(sheets):
            parts.append(("xl/worksheets/sheet{}.xml".format(i + 1), sheet_xml(rows)))
        for name, data in parts:
            archive.writestr(name, data.encode("utf-8"))
    finally:
        archive.close()


def export_excel(results, path):
    summary = [[title for _, title in COLUMNS]]
    for r in results:
        summary.append([r.get(key) for key, _ in COLUMNS])

    details = [["File", "Type", "Name"]]
    for r in results:
        for name in r["sheet_names"]:
            details.append([r["file"], "Sheet", name])
        for name in r["view_names"]:
            details.append([r["file"], "3D view", name])
        for name in r["link_names"]:
            details.append([r["file"], "Revit link", name])
        for name in r["cad_link_names"]:
            details.append([r["file"], "CAD link", name])

    try:
        write_xlsx(path, [("Summary", summary), ("Sheets, views and links", details)])
    except IOError as ex:
        forms.alert("Could not save the file (is it open in Excel?)\n{}".format(ex))
        return
    if forms.alert("Saved to:\n{}\n\nOpen it now?".format(path),
                   yes=True, no=True):
        os.startfile(path)


# ---------------------------------------------------------------- main
def bring_to_front(output):
    """Raise the output window above Revit (it can open behind it)."""
    try:
        output.show()
        window = output.window
        window.WindowState = type(window.WindowState).Normal  # un-minimise
        window.TopMost = True    # toggling TopMost gets past Windows'
        window.Activate()        # rule against windows stealing focus
        window.TopMost = False
    except Exception:
        pass  # purely cosmetic, never stop the report for it


def main():
    results, excel_path = ask_user()
    if not results:
        return
    output = script.get_output()
    show_report(output, results)
    bring_to_front(output)
    if excel_path:
        export_excel(results, excel_path)


main()
