/** One anchored object of a sheet's drawing, named by its `objectId`. Get it from `Sheet.drawing(objectId)` or
 *  `listDrawings()`; each is an instance of the subclass its kind selects (`Picture`, `Chart`, `Shape`,
 *  `Slicer`), and a `Drawing` itself for any other object. Narrow with the typed lookups (`Sheet.chart(id)`, ...).
 *  The sheet keeps one handle per object id, so every lookup returns the same object. Once the object is
 *  removed, every member but `sheet`, `objectId` and `kind` fails with `StatusCode.NotFound`; a `restoreDrawing`
 *  that puts the same id back makes the handle address it again. Remove an object with `Sheet.removeDrawing`. */
export interface Drawing {
  /** The sheet whose drawing holds the object. */
  readonly sheet: Sheet;
  /** The object's id in the sheet's drawing. */
  readonly objectId: number;
  /** The object's kind. */
  readonly kind: DrawingObjectKind;
  /** The object's name, read from the sheet's drawing on each access. */
  readonly name: string;
  /** Reads the object's name, description, visibility and anchor. */
  getDrawingProperties(): DrawingProperties;
  /** Applies the fields `patch` names, valid for every kind; the object's other elements are kept. The anchor
   *  merges key by key. See {@link DrawingPatch} for the `null` rules. */
  update(patch: DrawingPatch): void;
}

/** A picture of a sheet's drawing; also has the members of {@link Drawing}. Add one with `Sheet.addPicture`. */
export interface Picture extends Drawing {
  /** Reads the picture's format, pixel size, a copy of its media bytes, rotation and flips. Fails with
   *  `StatusCode.NotFound` when the picture's media part is missing. */
  getProperties(): PictureProperties;
  /** Applies the fields `patch` names: the {@link PicturePatch} keys and the {@link DrawingPatch} keys (name,
   *  description, hidden, anchor). Every key is checked before anything changes, so a rejected patch leaves the
   *  picture as it was. */
  update(patch: PicturePatch & DrawingPatch): void;
  /** Makes the picture item `zOrderIndex` of `Sheet.listDrawings()`, whose order is the stacking order (0 is the
   *  back). */
  setZOrder(zOrderIndex: number): void;
  /** Captures the picture with its list position, element and dependent parts as opaque bytes for
   *  `Sheet.restoreDrawing`. */
  snapshot(): Uint8Array<ArrayBuffer>;
}

/** A chart of a sheet's drawing; also has the members of {@link Drawing}. Add one with `Sheet.addChart`. */
export interface Chart extends Drawing {
  /** Reads the typed view of the chart. */
  getProperties(): ChartProperties;
  /** Makes the chart item `zOrderIndex` of `Sheet.listDrawings()`, whose order is the stacking order (0 is the
   *  back). */
  setZOrder(zOrderIndex: number): void;
  /** Captures the chart with its list position, element and dependent parts as opaque bytes for
   *  `Sheet.restoreDrawing`. */
  snapshot(): Uint8Array<ArrayBuffer>;
  /** Resolves the chart's series against the current cell values. */
  getData(): ChartData;
  /** Resolves the series as if `overrides` were applied to the chart; the workbook is not changed. */
  getPreview(overrides: ChartPreviewOverridesInput): ChartData;
  /** Replaces plot group `plot` with `type`, one of `Bar`, `Line`, `Area`, `Pie`, `Doughnut` and `Scatter` (any
   *  other {@link ChartPlotType} fails with `StatusCode.InvalidArgument`). `options.barDirection` is for `Bar`
   *  only (`Column` when omitted; on another type it throws `TypeError`); `options.grouping` (default `Clustered`)
   *  applies to bar, line and area. `getProperties().plots[plot]` passes as `type`, `barDirection` and
   *  `grouping`.
   *
   *  Formatting carries over as Excel carries it. Between bar, column and area each series keeps its fill, theme
   *  colours, gradients and patterns included; a change to or from line or scatter re-derives the series colour. A
   *  chart without chart style parts (as `addChart` creates one) keeps its series and point formatting, pie and
   *  doughnut included: a line plot drops every line when the series line is hidden and then shows no markers, and
   *  a scatter plot hides every line (2 pt wide when the series line, or a point's own line, was visible with a
   *  width, 3 pt otherwise) and keeps only shown markers. A change between category and value axes (scatter to or
   *  from bar, line or area) converts the axes in place, each keeping its id, direction, gridlines, title, ticks
   *  and formatting; every type change drops a category axis's label and mark intervals. */
  setType(
    plot: number,
    type: ChartPlotType,
    options?: { barDirection?: ChartBarDirection | null; grouping?: ChartGrouping | null },
  ): void;
  /** Sets the chart title text, or removes the title with `null`. A {@link ChartTitleFieldsInput} sets that kind, so
   *  a title of kind `ChartTitleKind.Auto` returns the title to Excel's automatic one. An empty string fails with
   *  `StatusCode.InvalidArgument`. */
  setTitle(title: string | ChartTitleFieldsInput | null): void;
  /** Replaces the legend with `legend` (the record `getProperties().legend` returns), or with `null` removes it
   *  (doing nothing when the chart has none). `hiddenEntries` holds legend entry `c:idx` values. */
  setLegend(legend: ChartLegendFieldsInput | null): void;
  /** Updates the legend with the keys `patch` names, creating it when absent. */
  updateLegend(patch: ChartLegendPatch): void;
  /** Updates the axis `axis`, an axis id or a {@link ChartAxisKey}; an axis the chart lacks fails with
   *  `StatusCode.NotFound`. */
  updateAxis(axis: ChartAxisRef, patch: ChartAxisPatch): void;
  /** Updates how blanks are plotted, whether hidden cells are skipped and whether `#N/A` draws as blank. */
  updateDisplay(patch: ChartDisplayPatch): void;
  /** Updates the series `seriesId` (its `c:idx`) of plot group `plot`; a series id the plot lacks fails with
   *  `StatusCode.NotFound`. */
  updateSeries(plot: number, seriesId: number, patch: ChartSeriesPatch): void;
  /** Replaces the formatting of data point `pointIndex` with `point` (a {@link ChartPoint} read back; its `index`
   *  is ignored), or with `null` removes it (doing nothing when the point has none). A marker without a `symbol` and
   *  a line end without a `type` fail with a `TypeError`. */
  setPoint(plot: number, seriesId: number, pointIndex: number, point: ChartPoint | null): void;
  /** Updates the formatting of data point `pointIndex` with the keys `patch` names. An empty patch changes
   *  nothing; a point whose override ends up empty loses it (as `setPoint(..., null)` does). */
  updatePoint(plot: number, seriesId: number, pointIndex: number, patch: ChartPointPatch): void;
  /** Updates plot group `plot`. */
  updatePlot(plot: number, patch: ChartPlotPatch): void;
  /** Replaces the chart filter: the series by `c:idx` and the categories by position that `filter` lists are
   *  hidden, and an omitted list hides none. */
  setFilter(filter: ChartFilterInput): void;
  /** Appends a series to plot group `plot` and returns its `seriesId` (`c:idx`). */
  addSeries(plot: number, input: ChartSeriesInput): number;
  /** Removes the series `seriesId` (its `c:idx`) from plot group `plot`. */
  removeSeries(plot: number, seriesId: number): void;
  /** Rebuilds every series from `source.range`, keeping the chart kind and each series' formatting by index, and
   *  clears the filter. A header flag that is omitted or `null` follows Excel's detection. */
  setSource(source: ChartSourceInput): void;
}

/** A shape, connector or group of a sheet's drawing; also has the members of {@link Drawing}. Add one with
 *  `Sheet.addShape`; removing a group removes its children. */
export interface Shape extends Drawing {
  /** Reads the shape's geometry, text and paint. */
  getProperties(): ShapeProperties;
  /** Reads what the shape draws: its fill, outline, font and text colour and size, with its style references resolved
   *  against the workbook's current theme. `null` for a group, or when the object no longer exists. */
  getEffectiveStyle(): ShapeEffectiveStyle | null;
  /** Applies the fields `patch` names: the {@link ShapePatch} keys and the {@link DrawingPatch} keys (name,
   *  description, hidden, anchor). Every key is checked before anything changes, so a rejected patch leaves the
   *  shape as it was; every other part of its XML is kept. */
  update(patch: ShapePatch & DrawingPatch): void;
  /** Makes the shape item `zOrderIndex` of `Sheet.listDrawings()`, whose order is the stacking order (0 is the
   *  back). */
  setZOrder(zOrderIndex: number): void;
  /** Captures the shape, connector or group (a group with its children) with its list position and element as
   *  opaque bytes for `Sheet.restoreDrawing`. */
  snapshot(): Uint8Array<ArrayBuffer>;
}

/** A table slicer, through its drawing frame; also has the members of {@link Drawing}. Add one with
 *  `Sheet.addSlicer`. Removing its table or sheet, taking its column out of the table (by a delete or a resize) or
 *  deleting all the rows or columns under a frame that moves and sizes with cells removes the slicer, unless
 *  `Sheet.deleteRows` / `Sheet.deleteColumns` keep the frame.
 *
 *  Unlike {@link Shape}, a slicer cannot be renamed and has no `snapshot`. Its name is the key that ties the
 *  drawing frame to the slicer part and cannot change, and a snapshot would have to capture the slicer cache and
 *  extension parts that live outside the drawing part. */
export interface Slicer extends Drawing {
  /** Reads the slicer's caption, cache, table column and layout. */
  getProperties(): SlicerProperties;
  /** Applies the fields `patch` names: the {@link SlicerPatch} keys and the {@link DrawingPatch} keys except
   *  `name` (a slicer cannot be renamed). Every key is checked before anything changes, so a rejected patch
   *  leaves the slicer as it was; every other part of its XML is kept. */
  update(patch: SlicerPatch & Omit<DrawingPatch, 'name'>): void;
  /** Makes the slicer item `zOrderIndex` of `Sheet.listDrawings()`, whose order is the stacking order (0 is the
   *  back). */
  setZOrder(zOrderIndex: number): void;
}
