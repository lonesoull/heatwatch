// HeatWatch v2 - Landsat 8/9 land surface temperature for Perungudi and Poompuhar.
// Paste into https://code.earthengine.google.com (free account, non-commercial use).
// Output: median pre-monsoon (Mar-Jun) LST at 30 m, 2021-2026, plus a GeoTIFF export per site.

var sites = {
  Perungudi: ee.Geometry.Point([80.242, 12.961]).buffer(4000),
  Poompuhar: ee.Geometry.Point([79.855, 11.143]).buffer(4000)
};

// Collection 2 Level-2: ST_B10 is surface temperature in Kelvin after scaling.
function prep(img) {
  var qa = img.select('QA_PIXEL');
  var clear = qa.bitwiseAnd(1 << 3).eq(0)      // cloud
    .and(qa.bitwiseAnd(1 << 4).eq(0))          // cloud shadow
    .and(qa.bitwiseAnd(1 << 1).eq(0));         // dilated cloud
  var lst = img.select('ST_B10').multiply(0.00341802).add(149.0).subtract(273.15).rename('LST_C');
  // apply the Collection 2 scale and offset before NDVI: with the -0.2 offset, raw DN ratios are wrong
  var sr = img.select(['SR_B4', 'SR_B5']).multiply(0.0000275).add(-0.2);
  var ndvi = sr.normalizedDifference(['SR_B5', 'SR_B4']).rename('NDVI');
  return lst.addBands(ndvi).updateMask(clear).copyProperties(img, ['system:time_start']);
}

var col = ee.ImageCollection('LANDSAT/LC08/C02/T1_L2')
  .merge(ee.ImageCollection('LANDSAT/LC09/C02/T1_L2'))
  .filterDate('2021-01-01', '2026-12-31')
  .filter(ee.Filter.calendarRange(3, 6, 'month'))
  .map(prep);

var vis = {min: 28, max: 48, palette: ['313695', '74add1', 'ffffbf', 'f46d43', 'a50026']};

Object.keys(sites).forEach(function (name) {
  var roi = sites[name];
  var img = col.filterBounds(roi).median().clip(roi);
  Map.addLayer(img.select('LST_C'), vis, name + ' LST (C)');
  print(name, 'scenes used', col.filterBounds(roi).size());
  print(name, 'LST stats', img.select('LST_C').reduceRegion({
    reducer: ee.Reducer.percentile([10, 50, 90]), geometry: roi, scale: 30, maxPixels: 1e9}));
  Export.image.toDrive({image: img.select(['LST_C', 'NDVI']).toFloat(), description: 'HeatWatch_LST_' + name,
    region: roi, scale: 30, crs: 'EPSG:4326', maxPixels: 1e9});
});
Map.centerObject(sites.Perungudi, 13);

// Next: upload locality polygons as an asset and use reduceRegions(mean) to fill the HVI
// "Land surface temp" column in HeatWatch_Workbook.xlsx with real values.
