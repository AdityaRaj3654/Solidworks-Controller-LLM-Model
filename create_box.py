import win32com.client
import pythoncom
import time
import logging
import os

def setup_logging():
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s'
    )

def create_box(width=10, length=50, height=30):
    """
    Create a box with specified dimensions in millimeters
    """
    setup_logging()
    logging.info(f"Creating box with dimensions: {width}x{length}x{height}mm")
    sw = None
    
    try:
        # Initialize COM
        pythoncom.CoInitialize()
        
        # Create SolidWorks instance
        sw = win32com.client.Dispatch("SLDWORKS.Application.29")
        if not sw:
            raise Exception("Failed to create SolidWorks instance")
        logging.info("Created SolidWorks instance")
        
        # Make SolidWorks visible
        sw.Visible = True
        time.sleep(2)  # Wait for UI to initialize
        
        # Create new part
        new_doc = sw.NewDocument("C:\\ProgramData\\SOLIDWORKS\\SOLIDWORKS 2021\\templates\\part.prtdot", 1, 0, 0)
        if not new_doc:
            raise Exception("Failed to create new part document")
        logging.info("Created new part document")
        
        # Get the model document
        model_doc = sw.ActiveDoc
        if not model_doc:
            raise Exception("Failed to get active document")
        logging.info("Got active document")
        
        # Set units to millimeters
        model_doc.SetUserPreferenceIntegerValue(4, 0)  # swUnitsSystem, swMM
        logging.info("Set units to millimeters")
        
        # Select front plane
        result = model_doc.Extension.SelectByID2("Front Plane", "PLANE", 0, 0, 0, False, 0, None, 0)
        if not result:
            raise Exception("Failed to select front plane")
        logging.info("Selected front plane")
        
        # Create sketch
        sw.RunCommand(235, "")  # New Sketch command
        time.sleep(0.5)
        logging.info("Created new sketch")
        
        # Get the sketch manager
        sketch_mgr = model_doc.SketchManager
        if not sketch_mgr:
            raise Exception("Failed to get sketch manager")
        
        # Create rectangle
        sw.RunCommand(414, "")  # Rectangle command
        time.sleep(0.5)
        
        # Create rectangle points
        x1 = float(-width/(2*1000))  # Convert to meters and center at origin
        y1 = float(-length/(2*1000))
        x2 = float(width/(2*1000))
        y2 = float(length/(2*1000))
        
        # Create rectangle using sketch manager
        result = sketch_mgr.CreateCornerRectangle(x1, y1, 0, x2, y2, 0)
        if not result:
            raise Exception("Failed to create rectangle")
        logging.info("Created rectangle")
        
        # Exit sketch
        sw.RunCommand(236, "")  # Exit Sketch command
        time.sleep(0.5)
        logging.info("Exited sketch")
        
        # Select sketch for extrusion
        result = model_doc.Extension.SelectByID2("Sketch1", "SKETCH", 0, 0, 0, False, 0, None, 0)
        if not result:
            raise Exception("Failed to select sketch for extrusion")
        logging.info("Selected sketch for extrusion")
        
        # Create extrusion
        sw.RunCommand(237, "")  # Extrude command
        time.sleep(0.5)
        
        # Set extrusion depth
        depth = float(height/1000)  # Convert to meters
        feature = model_doc.FeatureManager.FeatureExtrusion2(
            True,   # Merge
            False,  # On/Off
            False,  # Reverse direction
            0,      # Draft angle
            0,      # Draft outward
            depth,  # Depth
            0.01,   # Draft angle2
            False,  # Thin feature
            False,  # Offset thin feature
            False,  # Use default plane
            False,  # Use default plane2
            False,  # Create solid
            False,  # Runtime quality
            0,      # Feature scope
            0       # Feature scope2
        )
        
        if not feature:
            raise Exception("Failed to create extrusion")
        logging.info("Created extrusion")
        
        # Force rebuild
        model_doc.ForceRebuild3(False)
        logging.info("Rebuilt model")
        
        logging.info("Box creation completed successfully")
        return True
        
    except Exception as e:
        logging.error(f"Error creating box: {str(e)}")
        return False
        
    finally:
        # Clean up
        pythoncom.CoUninitialize()

if __name__ == "__main__":
    create_box()  # Will create a box with dimensions 10x50x30 mm 