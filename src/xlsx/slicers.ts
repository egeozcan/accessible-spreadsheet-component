/** What reading and writing slicers share. */

export const SLICER = 'http://schemas.microsoft.com/office/drawing/2010/slicer';
/** Where a worksheet lists its slicers on tables, and those on pivot tables */
export const TABLE_SLICERS = '{3A4CF648-6AED-40F4-86FF-DC5316D8AED3}';
export const PIVOT_SLICERS = '{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}';
/** What a slicer looks like when it says nothing */
export const USUAL_STYLE = 'SlicerStyleLight1';
/** The name Excel keeps for each cache of slicers; it stands for nothing */
export const CACHE_NAME = /^(Slicer|NativeTimeline)_/;
