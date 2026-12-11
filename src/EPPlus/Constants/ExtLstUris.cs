/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/14/2020         EPPlus Software AB       EPPlus 5.5
 *************************************************************************************************/
namespace OfficeOpenXml.Constants
{
    internal class ExtLstUris
    {
        //Legacy Object Wrapper
        internal const string LegacyObjectWrapperUri = "{63B3BB69-23CF-44E3-9099-C40C66FF867C}";

        //Pivot Table
        internal const string PivotTableDefinitionUri = "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}";
        internal const string PivotTableDataUri = "{44433962-1CF7-4059-B4EE-95C3D5FFCF73}";
        internal const string PivotTableServerFormatsUri = "{C510F80B-63DE-4267-81D5-13C33094786E}";
        internal const string PivotTableUISettingsUri = "{E67621CE-5B39-4880-91FE-76760E9C1902}";
        internal const string PivotTableDefinition16Uri = "{747A6164-185A-40DC-8AA5-F01512510D54}";

        //Pivot Table Cache Defintion
        internal const string PivotCacheDefinitionUri = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}";           //Excel require lower case on 48be???
        internal const string TimelinePivotCacheDefinitionUri = "{5DA0FC9A-693D-419c-AD59-312A39285967}";
        internal const string PivotCacheIdVersionUri = "{ABF5C744-AB39-4b91-8756-CFA1BBC848D5}";

        //Slicer
        internal const string SlicerCachePivotTablesUri = "{03082B11-2C62-411c-B77F-237D8FCFBE4C}";
        internal const string TableSlicerCacheUri = "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}";
        internal const string SlicerCacheHideItemsWithNoDataUri = "{470722E0-AACD-4C17-9CDC-17EF765DBC7E}";

        //Slicer in worksheet
        internal const string WorkbookSlicerPivotTableUri = "{BBE1A952-AA13-448e-AADC-164F8A28A991}";
        internal const string WorkbookSlicerTableUri = "{46BE6895-7355-4a93-B00E-2C351335B9C9}";
        
        //Slicer in worksheet
        internal const string WorksheetSlicerPivotTableUri = "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}";        
        internal const string WorksheetSlicerTableUri = "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}";

        //Slicer styles
        internal const string SlicerStylesDxfCollectionUri = "{46F421CA-312F-682f-3DD2-61675219B42D}";
        internal const string SlicerStylesUri = "{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}";

        internal const string DataValidationsUri = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";


        internal const string DynamicArrayPropertiesUri = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";
        internal const string RichValueDataUri = "{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}";


        internal const string ConditionalFormattingUri = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";
        internal const string ExtChildUri = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";

        //Feature property bag refrence used for checkboxes is styling. (xfComplementXf)
        /// <summary>
        /// NOT FOR DXF
        /// </summary>
        internal const string FeaturePropertyBag = "{C7286773-470A-42A8-94C5-96B5CB345126}";
        //dxfComplementExt
        /// <summary>
        /// FOR DXF
        /// </summary>
        internal const string FeaturePropertyBagDxf = "{0417FA29-78FA-4A13-93AC-8FF0FAFDF519}";

        internal const string Connection2010Uri = "{DE250136-89BD-433C-8126-D09CA5730AF9}";
        //Chart
        internal const string DisplayNaAsBlankUri = "{56B9EC1D-385E-4148-901F-78D8002777C0}";

        internal const string InvertIfNegativeFill = "{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}";
        //internal const string InvertIfNegagiveFillColor = "{02D57815-91ED-43cb-92C2-25804820EDAC}";
    }
}

