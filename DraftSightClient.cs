using DraftSight.Interop.dsAutomation;
using Microsoft.Extensions.Logging;
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace DraftSightMcpServer
{
    public class DraftSightClient
    {
        private Application? _dsApp;

        public bool IsConnected => _dsApp != null;
        Logger _logger = new Logger();

        /// <summary>
        /// Connects to the running DraftSight application instance.
        /// </summary>
        /// <returns></returns>
        public bool Connect()
        {
            try
            {
                object obj = ComHelper.GetActiveObject("DraftSight.Application");
                _dsApp = (Application)obj;
                if (_dsApp != null)
                {
                    Helper.setInstance(_dsApp);
                    _dsApp.AbortRunningCommand();
                    return true;
                }
            }
            catch (COMException ex)
            {
                Console.Error.WriteLine($"DraftSight is not running or COM registration is missing. COM error: {ex.Message}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to connect to DraftSight: {ex.Message}");
            }
            return false;
        }
        /// <summary>
        /// Gets the active document in DraftSight
        /// </summary>
        /// <returns></returns>
        /// <exception cref="InvalidOperationException"></exception>
        private Document? GetActiveDocument()
        {
            if (_dsApp == null)
            {
                if (!Connect())
                {
                    _logger.LogError("Not connected to DraftSight. Please start DraftSight first.");
                    throw new InvalidOperationException("Not connected to DraftSight. Please start DraftSight first.");
                }
            }
            return _dsApp?.GetActiveDocument();
        }

        /// <summary>
        /// Opens DWG file from specified path in DraftSight
        /// </summary>
        /// <param name="filePath"></param>
        /// <returns></returns>
        public bool OpenDrawing(string filePath)
        {
            if (_dsApp == null && !Connect())
            {
                return false;
            }

            try
            {
                _dsApp!.AbortRunningCommand();
                Document doc = _dsApp.OpenDocument2(
                    filePath,
                    dsDocumentOpenOption_e.dsDocumentOpen_Default,
                    dsEncoding_e.dsEncoding_Default
                );
                return doc != null;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error opening drawing '{filePath}': {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Saves the current active drawging file in DraftSight
        /// </summary>
        /// <param name="filePath"></param>
        /// <returns></returns>
        public bool SaveDrawing(string? filePath = null)
        {
            Document? doc = GetActiveDocument();
            if (doc == null)
            {
                Console.Error.WriteLine("No active document to save.");
                return false;
            }

            try
            {
                string path = filePath ?? doc.GetPathName();
                if (string.IsNullOrEmpty(path))
                {
                    Console.Error.WriteLine("Document has no path. Please specify a file path to save.");
                    return false;
                }

                dsDocumentSaveError_e saveError;
                doc.SaveAs2(
                    path,
                    dsDocumentSaveAsOption_e.dsDocumentSaveAs_R2018_DWG,
                    true, // overwrite
                    out saveError
                );

                if (saveError == dsDocumentSaveError_e.dsDocumentSave_Succeeded)
                {
                    return true;
                }
                else
                {
                    Console.Error.WriteLine($"Save failed with error code: {saveError}");
                    return false;
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error saving drawing: {ex.Message}");
                return false;
            }
        }

        public bool AddText(double x, double y, double z, double height, double angle, string text, string? layerName = null)
        {
            Document? doc = GetActiveDocument();
            if (doc == null)
            {
                Console.Error.WriteLine("No active document.");
                return false;
            }

            try
            {
                Model model = doc.GetModel();
                SketchManager sketchMgr = model.GetSketchManager();

                _dsApp!.AbortRunningCommand();

                // Define note bounding box. Standard note is top-left x1, y1, z1 to bottom-right x2, y2, z2.
                // We estimate a reasonable width based on text length and height.
                double width = Math.Max(height * text.Length * 1.5, 10.0);
                double x1 = x;
                double y1 = y;
                double z1 = z;
                double x2 = x + width;
                double y2 = y - height;
                double z2 = z;

                string[] textLines = new string[] { text };
                Note note = sketchMgr.InsertNote(x1, y1, z1, x2, y2, z2, textLines);

                if (note != null)
                {
                    if (!string.IsNullOrEmpty(layerName))
                    {
                        // Try to assign the layer
                        try
                        {
                            note.Layer = layerName;
                        }
                        catch (Exception ex)
                        {
                            Console.Error.WriteLine($"Warning: Could not assign text to layer '{layerName}': {ex.Message}");
                        }
                    }
                    return true;
                }
                return false;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error adding text: {ex.Message}");
                return false;
            }
        }

        #region Layer functions
        public string GetActiveLayer()
        {
            Document? doc = GetActiveDocument();
            if (doc == null)
            {
                Console.Error.WriteLine("No active document.");
                return string.Empty;
            }
            try
            {
                LayerManager layerManager = doc.GetLayerManager();
                Layer activeLayer = layerManager.GetActiveLayer();
                return activeLayer?.Name ?? string.Empty;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error getting active layer: {ex.Message}");
                return string.Empty;
            }
        }
        public bool SetActiveLayer(string name)
        {
            Document? doc = GetActiveDocument();
            if (doc == null)
            {
                Console.Error.WriteLine("No active document.");
                return false;
            }
            try
            {
                LayerManager layerManager = doc.GetLayerManager();
                Layer layer = layerManager.GetLayer(name);
                if (layer != null)
                {
                    Layer lyr = layerManager.GetLayer(name);
                    lyr.Activate();
                    return true;
                }
                else
                {
                    Console.Error.WriteLine($"Layer '{name}' not found.");
                    return false;
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error setting active layer to '{name}': {ex.Message}");
                return false;
            }
        }

        public string GetEntityLayer(object entity)
        {
            try
            {
                EntityHelper entityHelper = _dsApp!.GetEntityHelper();
                string layerName = entityHelper.GetLayer(entity);
                return layerName;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error getting entity layer: {ex.Message}");
                return string.Empty;
            }
        }

        public bool SetEntityLayer(object entity, string layerName)
        {
            try
            {
                EntityHelper entityHelper = _dsApp!.GetEntityHelper();
                entityHelper.SetLayer(entity, layerName);
                return true;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error setting entity layer: {ex.Message}");
                return false;
            }
        }

        public bool SetEntitiesLayer(List<object> entities, string layerName)
        {
            try
            {
                EntityHelper entityHelper = _dsApp!.GetEntityHelper();
                foreach (var entity in entities)
                {
                    entityHelper.SetLayer(entity, layerName);
                }
                return true;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error setting entities layer: {ex.Message}");
                return false;
            }
        }

        public List<LayerInfo> ListLayers()
        {
            var layersList = new List<LayerInfo>();
            Document? doc = GetActiveDocument();
            if (doc == null)
            {
                return layersList;
            }

            try
            {
                LayerManager layerManager = doc.GetLayerManager();
                object[] layers = (object[])layerManager.GetLayers();
                Layer activeLayer = layerManager.GetActiveLayer();

                foreach (var layerObj in layers)
                {
                    if (layerObj is Layer layer)
                    {
                        Color color = layer.Color;
                        layersList.Add(new LayerInfo
                        {
                            Name = layer.Name,
                            IsActive = layer.Name.Equals(activeLayer?.Name, StringComparison.OrdinalIgnoreCase),
                            ColorIndex = color?.GetColorIndex() ?? -1,
                            Frozen = layer.Frozen,
                            Locked = layer.Locked,
                            EntitiesOnLayer = GetEntitiesOnLayer(layer.Name, out dynamic entityTypes),
                            EntityTypes = entityTypes
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error listing layers: {ex.Message}");
            }

            return layersList;
        }

        public bool CreateLayer(string name, int colorIndex = 7)
        {
            Document? doc = GetActiveDocument();
            if (doc == null)
            {
                Console.Error.WriteLine("No active document.");
                return false;
            }

            try
            {
                LayerManager layerManager = doc.GetLayerManager();

                // DraftSight API adds layer
                Layer layer;
                dsCreateObjectResult_e result;
                layerManager.CreateLayer(name, out layer, out result);
                if (layer != null)
                {
                    if (colorIndex >= 0 && colorIndex <= 255)
                    {
                        Color color = layer.Color;
                        if (color != null)
                        {
                            color.SetColorByIndex(colorIndex);
                            layer.Color = color;
                        }
                    }
                    return true;
                }
                return false;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error creating layer '{name}': {ex.Message}");
                return false;
            }
        }

        public bool SetLayerColor(string name, int colorIndex)
        {
            Document? doc = GetActiveDocument();
            if (doc == null)
            {
                Console.Error.WriteLine("No active document.");
                return false;
            }
            try
            {
                LayerManager layerManager = doc.GetLayerManager();
                Layer layer = layerManager.GetLayer(name);
                if (layer != null)
                {
                    Color color = layer.Color;
                    if (color != null)
                    {
                        color.SetColorByIndex(colorIndex);
                        layer.Color = color;
                        return true;
                    }
                }
                else
                {
                    Console.Error.WriteLine($"Layer '{name}' not found.");
                }
                return false;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error setting color for layer '{name}': {ex.Message}");
                return false;
            }
        }

        public List<dynamic> GetEntitiesOnLayer(string layerName, out dynamic EntityTypes)
        {
            EntityTypes = null;

            Document? doc = GetActiveDocument();
            SketchManager sktchMgr = doc.GetModel()?.GetSketchManager(); // Ensure model is initialized before accessing layers
            SelectionManager sm = doc.GetSelectionManager();
            SelectionFilter sf = sm.GetSelectionFilter();
            sf.Clear();

            foreach (dsObjectType_e entityType in Enum.GetValues(typeof(dsObjectType_e)))
            {
                sf.AddEntityType(entityType);
            }

            if (doc == null)
            {
                Console.Error.WriteLine("No active document.");
                return new List<dynamic>();
            }
            try
            {
                LayerManager layerManager = doc.GetLayerManager();
                Layer layer = layerManager.GetLayer(layerName);
                string[] layers = new string[] { layerName };
                if (layer != null)
                {
                    sktchMgr.GetEntities(sf, layers, out object enttype, out object entitiesOnLayer);
                    EntityTypes = ((dsObjectType_e[])enttype);
                    return ((object[])entitiesOnLayer).ToList<dynamic>();
                }
                else
                {
                    Console.Error.WriteLine($"Layer '{layerName}' not found.");
                    return new List<dynamic>();
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error getting entities on layer '{layerName}': {ex.Message}");
                return new List<dynamic>();
            }
        }


        #endregion

        #region Block functions
        public List<BlockInfo> ListBlocks()
        {
            Logger _logger = new Logger();

            List<BlockInfo> blocksList = new List<BlockInfo>();
            Document? doc = GetActiveDocument();
            if (doc == null)
            {
                _logger.LogError("Document was null.");

                return blocksList;
            }
            try
            {

                object blocksobj = (object[])doc.GetBlockDefinitions();
                object[] blocks = (object[])blocksobj;
                _logger.LogInfo($"Found {blocks.Length} blocks in the document.");
                for (int i = 0; i < blocks.Length; i++)
                {
                    {
                        _logger.LogInfo($"Processing block object{i}");
                        if (blocks[i] is BlockDefinition block)
                        {
                            List<KeyValuePair<string, string>> attributes = new List<KeyValuePair<string, string>>();
                            object[] blockAttributes = (object[])block.GetAttributeDefinitions();
                            if (blockAttributes != null)
                            {
                                foreach (var attrObj in blockAttributes)
                                {
                                    if (attrObj is AttributeDefinition attr)
                                    {
                                        attributes.Add(new KeyValuePair<string, string>(attr.Name, attr.Value));
                                    }
                                }
                            }

                            object ins = block.GetBlockInstances(); // Ensure reference count is updated
                            object[] instances = (object[])block.GetBlockInstances();
                            int count = 0;
                            if (ins != null)
                                count = instances.Length;

                            blocksList.Add(new BlockInfo
                            {
                                Name = block.GetName(),
                                ReferenceCount = count,
                                Attributes = attributes
                            });
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                _logger.LogError($"Error listing blocks: {ex.Message}");
                throw new Exception(
                    $"Error listing blocks: {ex.Message}"
                );
                //Console.Error.WriteLine($"Error listing blocks: {ex.Message}");
            }
            return blocksList;
        }

        public BlockInfo GetBlock(string name)
        {
            Document? doc = GetActiveDocument();
            if (doc == null)
            {
                throw new InvalidOperationException("No active document.");
            }
            try
            {
                BlockDefinition block = doc.GetBlockDefinition(name);
                if (block != null)
                {
                    var attributes = new List<KeyValuePair<string, string>>();
                    object[] blockAttributes = (object[])block.GetAttributeDefinitions();
                    foreach (var attrObj in blockAttributes)
                    {
                        if (attrObj is AttributeDefinition attr)
                        {
                            attributes.Add(new KeyValuePair<string, string>(attr.Name, attr.Value));
                        }
                    }
                    object ins = block.GetBlockInstances(); // Ensure reference count is updated
                    object[] instances = (object[])block.GetBlockInstances();
                    int count = 0;
                    if (ins != null)
                        count = instances.Length;
                    return new BlockInfo
                    {
                        Name = block.GetName(),
                        ReferenceCount = count,
                        Attributes = attributes
                    };
                }
                else
                {
                    throw new KeyNotFoundException($"Block '{name}' not found.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error getting block '{name}': {ex.Message}");
                throw;
            }
        }

        public bool BlockExists(string blockName)
        {
            Document? doc = GetActiveDocument();
            return Helper.CheckBlockExists(doc!, blockName);
        }

        public bool InsertBlock(string blockName, double x, double y, double z, double scaleX = 1.0, double scaleY = 1.0, double scaleZ = 1.0, double rotation = 0.0)
        {
            Document? doc = GetActiveDocument();
            if (doc == null)
            {
                Console.Error.WriteLine("No active document.");
                return false;
            }
            try
            {
                Model model = doc.GetModel();
                SketchManager sketchMgr = model.GetSketchManager(); // Ensure model is initialized before inserting block
                BlockDefinition blockDef = doc.GetBlockDefinition(blockName);
                if (blockDef == null)
                {
                    Console.Error.WriteLine($"Block '{blockName}' not found.");
                    return false;
                }
                BlockInstance blockInstance;
                dsCreateObjectResult_e result;
                BlockInstance blkInstance = sketchMgr.InsertBlock2(blockName, x, y, z, scaleX, scaleY, scaleZ, rotation);
                return blkInstance != null;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error inserting block '{blockName}': {ex.Message}");
                return false;
            }
        }

        public bool CreateBlock(string blocknAME)
        {
            BlockDefinition bDef = null;

            Document doc = GetActiveDocument();

            CommandMessage cmdMsg = _dsApp.GetCommandMessage();
            cmdMsg.PromptForSelection(false, "Select entities to include in block", "Error selecting entities.");

            SelectionManager sm = doc.GetSelectionManager();
            int count = sm.GetSelectedObjectCount(dsSelectionSetType_e.dsSelectionSetType_Previous);

            if (count > 0)
            {
                object selObjects = sm.GetSelectedObjects(dsSelectionSetType_e.dsSelectionSetType_Previous, out object selectedObjectTypes);
                object[] selObjs = (object[])selObjects;
                int[] types = (int[])selectedObjectTypes;
                DispatchWrapper[] dispatchWrppr = new DispatchWrapper[selObjs.Length];
                for (int i = 0; i < selObjs.Length; i++)
                {
                    dispatchWrppr[i] = new DispatchWrapper(selObjs[i]);
                }
                List<MathPoint> mathPoints = Helper.GetObjectExtents(selObjs[0]);
                mathPoints[0].GetPosition(out double x1, out double y1, out double z1);
                bDef = doc.CreateBlockDefinition(blocknAME, "Ai automated block", x1, y1, z1, selectedObjectTypes, dispatchWrppr, dsBlockDefinitionEntities_e.dsBlockDefinitionEntities_ConvertToBlock);

                bDef.GetEntities(out object blockTypes, out object blockEntities);
                dsObjectType_e[] types1 = (dsObjectType_e[])blockTypes;
                cmdMsg.PrintLine(types1.Length.ToString() + " entities added to block definition.");

            }

            return bDef != null;
        }

        public List<dynamic> GetAllBlockRefs(string blockname)
        {
            Document doc = GetActiveDocument();
            BlockDefinition blockDef = doc.GetBlockDefinition(blockname);
            object blockRefs = blockDef.GetBlockInstances();
            return ((object[])blockRefs).ToList<dynamic>();
        }

        #endregion

        #region Geometry functions

        /// <summary>
        /// Creates a rectangle in the active DraftSight drawing using four lines.
        /// </summary>
        /// <param name="x">X coordinate of the bottom-left corner</param>
        /// <param name="y">Y coordinate of the bottom-left corner</param>
        /// <param name="width">Width of the rectangle (along X axis)</param>
        /// <param name="height">Height of the rectangle (along Y axis)</param>
        /// <param name="z">Z coordinate (default 0 for 2D drawings)</param>
        /// <returns>Array of the four Line objects created, or null on failure</returns>
        public Line[] CreateRectangle(double x, double y, double width, double height, double z = 0.0, Document dsDoc = null, string layout = "MODEL")
        {
            if (dsDoc == null)
            {
                dsDoc = Helper.getDocument();
            }

            ISketchManager sketchMgr = Helper.GetSketchManager(layout);

            // Calculate the four corners
            double x2 = x + width;
            double y2 = y + height;

            // Draw the four sides of the rectangle
            Line bottom = CreateLine(x, y, z, x2, y, z); // Bottom
            Line right = CreateLine(x2, y, z, x2, y2, z); // Right
            Line top = CreateLine(x2, y2, z, x, y2, z); // Top
            Line left = CreateLine(x, y2, z, x, y, z); // Left

            return new Line[] { bottom, right, top, left };
        }

        public Line CreateLine(double x, double y, double z, double x2, double y2, double z2)
        {
            ISketchManager sketchMgr = Helper.GetSketchManager("MODEL");
            return sketchMgr.InsertLine(x, y, z, x2, y2, z2);
        }

        public Circle CreateCircle(double centerX, double centerY, double centerZ, double radius)
        {
            ISketchManager sketchMgr = Helper.GetSketchManager("MODEL");
            return sketchMgr.InsertCircle(centerX, centerY, centerZ, radius);
        }



        #endregion
    }

    public class LayerInfo
    {
        public string Name { get; set; } = string.Empty;
        public bool IsActive { get; set; }
        public int ColorIndex { get; set; }
        public bool Frozen { get; set; }
        public bool Locked { get; set; }
        public List<object> EntitiesOnLayer { get; set; } = new List<object>();
        public int EntityCount => EntitiesOnLayer.Count;
        public List<dsObjectType_e> EntityTypes { get; set; } = new List<dsObjectType_e>();
    }

    public class BlockInfo
    {
        public string Name { get; set; } = string.Empty;
        public int ReferenceCount { get; set; }
        public List<KeyValuePair<string, string>> Attributes { get; set; } = new List<KeyValuePair<string, string>>();
    }

}
