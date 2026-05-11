import win32com.client
import pythoncom
import time
import logging
import os

class SolidWorksShapes:
    def __init__(self):
        self.setup_logging()
        self.sw = None
        self.model_doc = None
        self.sketch_mgr = None
        
    def setup_logging(self):
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s'
        )
        
    def initialize_solidworks(self):
        """Initialize SolidWorks and create a new part document"""
        try:
            # Initialize COM
            pythoncom.CoInitialize()
            
            # Create SolidWorks instance
            self.sw = win32com.client.Dispatch("SLDWORKS.Application.29")
            if not self.sw:
                raise Exception("Failed to create SolidWorks instance")
            logging.info("Created SolidWorks instance")
            
            # Make SolidWorks visible
            self.sw.Visible = True
            time.sleep(2)  # Wait for UI to initialize
            
            # Create new part
            new_doc = self.sw.NewDocument("C:\\ProgramData\\SOLIDWORKS\\SOLIDWORKS 2021\\templates\\part.prtdot", 1, 0, 0)
            if not new_doc:
                raise Exception("Failed to create new part document")
            logging.info("Created new part document")
            
            # Get the model document
            self.model_doc = self.sw.ActiveDoc
            if not self.model_doc:
                raise Exception("Failed to get active document")
            logging.info("Got active document")
            
            # Set units to millimeters
            self.model_doc.SetUserPreferenceIntegerValue(4, 0)  # swUnitsSystem, swMM
            logging.info("Set units to millimeters")
            
            return True
            
        except Exception as e:
            logging.error(f"Error initializing SolidWorks: {str(e)}")
            return False
            
    def create_sketch(self):
        """Create a new sketch on the front plane"""
        try:
            # Select front plane
            front_plane = self.model_doc.GetDefaultPlanes()[0]  # Get front plane
            if not front_plane:
                raise Exception("Failed to get front plane")
                
            # Select the plane
            front_plane.Select4(True, None)
            logging.info("Selected front plane")
            
            # Create sketch
            self.sw.RunCommand(235, "")  # New Sketch command
            time.sleep(0.5)
            logging.info("Created new sketch")
            
            # Get the sketch manager
            self.sketch_mgr = self.model_doc.SketchManager
            if not self.sketch_mgr:
                raise Exception("Failed to get sketch manager")
                
            return True
            
        except Exception as e:
            logging.error(f"Error creating sketch: {str(e)}")
            return False
            
    def exit_sketch(self):
        """Exit the current sketch"""
        try:
            self.sw.RunCommand(236, "")  # Exit Sketch command
            time.sleep(0.5)
            logging.info("Exited sketch")
            return True
        except Exception as e:
            logging.error(f"Error exiting sketch: {str(e)}")
            return False
            
    def create_rectangle(self, width=110, length=45):
        """Create a rectangle with specified dimensions in millimeters"""
        try:
            logging.info(f"Creating rectangle with dimensions: {width}x{length}mm")
            
            if not self.initialize_solidworks():
                return False
                
            if not self.create_sketch():
                return False
                
            # Create rectangle
            self.sw.RunCommand(414, "")  # Rectangle command
            time.sleep(0.5)
            
            # Create rectangle points
            x1 = float(-width/(2*1000))  # Convert to meters and center at origin
            y1 = float(-length/(2*1000))
            x2 = float(width/(2*1000))
            y2 = float(length/(2*1000))
            
            # Create rectangle using sketch manager
            result = self.sketch_mgr.CreateCornerRectangle(x1, y1, 0, x2, y2, 0)
            if not result:
                raise Exception("Failed to create rectangle")
            logging.info("Created rectangle")
            
            if not self.exit_sketch():
                return False
                
            logging.info("Rectangle creation completed successfully")
            return True
            
        except Exception as e:
            logging.error(f"Error creating rectangle: {str(e)}")
            return False
            
    def create_circle(self, radius=25):
        """Create a circle with specified radius in millimeters"""
        try:
            logging.info(f"Creating circle with radius: {radius}mm")
            
            if not self.initialize_solidworks():
                return False
                
            if not self.create_sketch():
                return False
                
            # Create circle
            self.sw.RunCommand(415, "")  # Circle command
            time.sleep(0.5)
            
            # Create circle at origin
            result = self.sketch_mgr.CreateCircle(0, 0, 0, radius/1000, 0, 0)
            if not result:
                raise Exception("Failed to create circle")
            logging.info("Created circle")
            
            if not self.exit_sketch():
                return False
                
            logging.info("Circle creation completed successfully")
            return True
            
        except Exception as e:
            logging.error(f"Error creating circle: {str(e)}")
            return False
            
    def close(self):
        """Clean up and close SolidWorks"""
        try:
            if self.model_doc:
                self.model_doc.Close(True)
            pythoncom.CoUninitialize()
            logging.info("Closed SolidWorks and cleaned up")
            return True
        except Exception as e:
            logging.error(f"Error closing SolidWorks: {str(e)}")
            return False

def main():
    # Create shapes instance
    shapes = SolidWorksShapes()
    
    try:
        # Create a rectangle with dimensions 37mm x 65mm
        shapes.create_rectangle(37, 65)
    finally:
        # Clean up
        shapes.close()

if __name__ == "__main__":
    main() 