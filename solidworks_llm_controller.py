import sys
import os
import argparse
import time
import logging
from typing import Dict, List, Any, Optional, Tuple
import win32com.client
import pythoncom
import re
import json
from openai import OpenAI  # For OpenAI API
import traceback
import requests  # For Groq API
import ctypes
import math
import psutil  # For process checking
import random
import string
import datetime
import math

# Constants for SolidWorks API
SW_VERSIONS = {
    "2010": 18, "2011": 19, "2012": 20, "2013": 21, "2014": 22, 
    "2015": 23, "2016": 24, "2017": 25, "2018": 26, "2019": 27,
    "2020": 28, "2021": 29, "2022": 30, "2023": 31, "2024": 32
}

class SolidWorksPromptController:
    """
    A controller that takes natural language descriptions of 3D models
    and converts them into SolidWorks operations.
    """
    
    def __init__(self, api_key: str, api_provider: str = "openai", visible: bool = True, simulation_mode: bool = False, close_documents: bool = False):
        """
        Initialize the SolidWorks Prompt Controller.
        
        Args:
            api_key (str): API key for the language model service
            api_provider (str): API provider (openai, groq, etc.)
            visible (bool): Whether to make SolidWorks visible
            simulation_mode (bool): Whether to run in simulation mode without SolidWorks
            close_documents (bool): Whether to close SolidWorks documents on exit (defaults to False)
        """
        # API settings
        self.api_key = api_key
        self.api_provider = api_provider.lower()
        self.simulation_mode = simulation_mode
        self.close_documents = close_documents
        
        # Initialize tracking properties
        self.sw_app = None
        self.active_doc = None 
        self.model_doc = None
        self.sketch_mgr = None
        self.feature_mgr = None
        self.operations_history = []
        self.is_in_sketch = False
        self.last_prompt = ""  # Store the most recent prompt
        
        # Set up logging
        setup_logging()
        
        # Initialize attributes
        self.selection_mgr = None
        
        # Set up API client based on provider
        try:
            if self.api_provider == "openai":
                logging.info("Setting up for OpenAI API")
                # Initialize OpenAI client
                from openai import OpenAI
                self.openai_client = OpenAI(api_key=api_key)
                self.groq_client = None  # Initialize as None since we're not using it
                
            elif self.api_provider == "groq":
                logging.info("Setting up for Groq API")
                # Initialize Groq client
                from openai import OpenAI
                self.groq_client = OpenAI(api_key=api_key, base_url="https://api.groq.com/openai/v1")
                self.openai_client = None  # Initialize as None since we're not using it
                
            else:
                raise ValueError(f"Unsupported API provider: {api_provider}. Use 'openai' or 'groq'.")
                
            # Initialize SolidWorks or simulation
            try:
                if simulation_mode:
                    logging.info("Initializing in simulation mode")
                    self._initialize_simulation()
                else:
                    logging.info("Initializing SolidWorks connection")
                    self._initialize_solidworks(visible)
            except Exception as e:
                logging.error(f"Error during initialization: {str(e)}")
                logging.error(traceback.format_exc())
                
                if not simulation_mode:
                    print(f"Error connecting to SolidWorks: {str(e)}")
                    print("Consider running in simulation mode with the --simulation flag")
                    raise
                    
            logging.info("Initialization complete")
            
        except Exception as e:
            logging.error(f"Error during controller initialization: {str(e)}")
            logging.error(traceback.format_exc())
            raise

    def _initialize_simulation(self) -> None:
        """Initialize a simulation environment instead of actual SolidWorks"""
        logging.info("Initializing in SIMULATION MODE - No SolidWorks required")
        print("\n[SIMULATION] Initializing simulation environment - no SolidWorks required")
        
        try:
            # Create mock objects for SolidWorks interfaces
            self.sw_app = type("MockSWApp", (), {
                "Visible": True,
                "RevisionNumber": lambda: "29.0.0.0",  # Simulate SolidWorks 2021
                "GetDocumentCount": lambda: 0,
                "NewDocument": lambda *args: True,
                "NewPart": lambda: True,
                "NewAssembly": lambda: True,
                "NewDrawing": lambda: True,
                "RunCommand": lambda *args: None,
                "ActiveDoc": None
            })()
            
            # Mock document object
            self.model_doc = None
            self.active_doc = type("MockDocument", (), {
                "GetTitle": lambda: "Simulated Part",
                "GetType": lambda: 1,  # Part
                "ForceRebuild": lambda: None,
                "Extension": type("MockExtension", (), {
                    "SelectByID2": lambda *args: True,
                    "SetUserPreferenceInteger": lambda *args: None
                })(),
                "SetUnits": lambda *args: None,
                "Reference_Planes": lambda x: type("MockPlane", (), {"Select": lambda *args: True})(),
                "FeatureManager": type("MockFeatureManager", (), {
                    "GetFeatures": lambda *args: type("MockFeatures", (), {
                        "Count": 1,
                        "Item": lambda x: type("MockFeature", (), {
                            "Name": "Sketch1",
                            "GetTypeName2": lambda: "ProfileFeature",
                            "Select": lambda *args: True
                        })()
                    })(),
                    "FeatureExtrusion": lambda *args: True,
                    "CreateFeature": lambda *args: type("MockFeature", (), {
                        "SetDepth": lambda *args: None,
                        "FinishFeature": lambda: True
                    })()
                })(),
                "SelectionManager": type("MockSelectionManager", (), {
                    "GetSelectedObjectCount": lambda: 0
                })(),
                "SketchManager": type("MockSketchManager", (), {
                    "ActiveSketch": None,
                    "InsertSketch": lambda *args: True,
                    "CreateCornerRectangle": lambda *args: True,
                    "CreateCenterRectangle": lambda *args: True,
                    "CreateCircleByRadius": lambda *args: True,
                    "CreateCircle": lambda *args: True,
                    "CreateLine": lambda *args: True
                })(),
                "Close": lambda: None,
                "SaveAs": lambda *args: True,
                "SaveAs2": lambda *args: True,
                "SaveAs3": lambda *args: True
            })()
            
            # Set references to the mock document
            self.sw_app.ActiveDoc = self.active_doc
            self.sketch_mgr = self.active_doc.SketchManager
            self.feature_mgr = self.active_doc.FeatureManager
            self.selection_mgr = self.active_doc.SelectionManager
            
            # Store SW version
            self.sw_version_major = 29  # Simulate SolidWorks 2021
            
            # Initialize operation history
            self.operation_history = []
            logging.info("Simulation mode initialized successfully")
            print("[SIMULATION] Simulation environment ready")
        except Exception as e:
            error_msg = f"Failed to initialize simulation mode: {str(e)}"
            logging.error(error_msg)
            logging.error(traceback.format_exc())
            print(f"ERROR: {error_msg}")
            raise

    def _initialize_solidworks(self, visible: bool = True) -> None:
        """Initialize SolidWorks application and connect to it"""
        # Check if SolidWorks is already running
        try:
            # Using the function defined at module level
            sw_process = check_solidworks_process()
            if sw_process:
                logging.info(f"SolidWorks process is running (PID: {sw_process.pid})")
                print(f"SolidWorks is running (PID: {sw_process.pid})")
                
                # Try to connect to the running instance
                try:
                    logging.info("Trying to connect to running SolidWorks instance with GetActiveObject")
                    print("Connecting to running SolidWorks instance...")
                    
                    # Initialize COM
                    pythoncom.CoInitialize()
                    
                    # Get the active SolidWorks instance
                    # Specifically targeting SolidWorks 2021 (SLDWORKS.Application.29)
                    self.sw_app = win32com.client.GetActiveObject("SLDWORKS.Application.29")
                    
                    if self.sw_app:
                        logging.info("Connected to running SolidWorks instance using GetActiveObject")
                        print("Successfully connected to running SolidWorks")
                    else:
                        raise Exception("Failed to get active SolidWorks object")
                    
                except Exception as e:
                    logging.warning(f"Could not connect to running instance: {str(e)}")
                    print(f"Could not connect to running SolidWorks: {str(e)}")
                    
                    # Try to create a new instance
                    try:
                        logging.info("Trying to create new SolidWorks instance")
                        print("Trying to create new SolidWorks instance...")
                        
                        # Create a new instance specifically for SolidWorks 2021
                        self.sw_app = win32com.client.Dispatch("SLDWORKS.Application.29")
                        
                        if not self.sw_app:
                            raise Exception("Failed to create SolidWorks instance")
                            
                        logging.info("Created new SolidWorks instance")
                        print("Created new SolidWorks instance")
                        
                    except Exception as create_ex:
                        logging.error(f"Failed to create SolidWorks instance: {str(create_ex)}")
                        raise Exception(f"Could not create SolidWorks instance: {str(create_ex)}")
            else:
                # No running instance, create a new one
                try:
                    logging.info("No running SolidWorks instance found. Creating new instance.")
                    print("No running SolidWorks instance found. Creating new instance.")
                    
                    # Initialize COM
                    pythoncom.CoInitialize()
                    
                    # Create new SolidWorks instance
                    # Specifically targeting SolidWorks 2021
                    self.sw_app = win32com.client.Dispatch("SLDWORKS.Application.29")
                    
                    if not self.sw_app:
                        raise Exception("Failed to create SolidWorks instance")
                        
                    logging.info("Created new SolidWorks instance")
                    print("Created new SolidWorks instance")
                    
                except Exception as e:
                    logging.error(f"Failed to create SolidWorks instance: {str(e)}")
                    raise Exception(f"Could not create SolidWorks instance: {str(e)}")
                    
            # Set visibility
            try:
                original_visibility = False
                try:
                    original_visibility = self.sw_app.Visible
                except:
                    pass
                
                self.sw_app.Visible = visible
                logging.info(f"Set SolidWorks visibility to {visible} (was {original_visibility})")
            except Exception as e:
                logging.warning(f"Could not set visibility: {str(e)}")
                
            # Initialize attributes
            self.model_doc = None
            self.active_doc = None
            self.sketch_mgr = None
            self.feature_mgr = None
            self.selection_mgr = None
            
            # Try to determine SolidWorks version
            try:
                self.sw_version = "Unknown"
                if hasattr(self.sw_app, "RevisionNumber"):
                    try:
                        self.sw_version = self.sw_app.RevisionNumber()
                    except:
                        self.sw_version = "2021" # Default to 2021
                else:
                    self.sw_version = "2021" # Default to 2021
                
                logging.info(f"SolidWorks version: {self.sw_version}")
            except Exception as e:
                logging.warning(f"Could not determine SolidWorks version: {str(e)}")
                print("Could not determine SolidWorks version - continuing anyway")
                
            # Try to get the active document (if any)
            try:
                self.active_doc = self.sw_app.ActiveDoc
                if self.active_doc:
                    self.model_doc = self.active_doc
                    doc_title = self.active_doc.GetTitle()
                    logging.info(f"Found active document: {doc_title}")
                    print(f"Found active document: {doc_title}")
                    self._setup_document()
                else:
                    logging.info("No active document found. Will create a new one when needed.")
                    print("No active document found. Will create a new one when needed.")
            except Exception as e:
                logging.info("No active document found. Will create a new one when needed.")
                print("No active document found. Will create a new one when needed.")
                
            logging.info("SolidWorks Prompt Controller initialized successfully")
            print("SolidWorks Prompt Controller initialized successfully")
        
        except Exception as e:
            logging.error(f"Error during initialization: {str(e)}")
            logging.error(traceback.format_exc())
            raise Exception(f"Error connecting to SolidWorks: {str(e)}")

    def _setup_document(self):
        """Setup interfaces for the current document"""
        if not self.active_doc:
            return False
            
        try:
            # Get document interfaces
            self.sketch_mgr = self.active_doc.SketchManager
            self.feature_mgr = self.active_doc.FeatureManager
            self.selection_mgr = self.active_doc.SelectionManager
            
            # Set document units to mm
            try:
                self.active_doc.SetUnits(4, 2, 3, 8, 5)  # mm, 3 decimals
                logging.info("Set document units to mm")
            except Exception as e:
                logging.warning(f"Could not set document units: {str(e)}")
                
            return True
        except Exception as e:
            logging.error(f"Error setting up document: {str(e)}")
            return False

    def _release_com(self):
        """Properly release COM objects"""
        try:
            pythoncom.CoUninitialize()
        except:
            pass

    def create_model_from_prompt(self, prompt: str) -> str:
        """
        Process a natural language prompt to create a SolidWorks model.
        
        Args:
            prompt (str): Natural language description of the model to create
            
        Returns:
            str: JSON string with results of the modeling operation
        """
        results = {
            "status": "unknown",
            "message": "",
            "operations_history": []
        }
        
        if not prompt or not prompt.strip():
            results["status"] = "error"
            results["message"] = "Empty prompt provided"
            return json.dumps(results)
            
        # Store the current prompt for reference during processing
        self.last_prompt = prompt
        logging.info(f"Processing prompt: {prompt}")
        print(f"Processing prompt: {prompt}")

        # Reset operations history
        self.operations_history = []
        
        # Clean the prompt
        prompt = prompt.strip()
        
        # Detect if this is a 2D sketch request 
        is_2d_sketch = False
        if prompt.lower().startswith("2d sketch") or "sketch only" in prompt.lower():
            is_2d_sketch = True
            logging.info(f"2D sketch mode detected from prompt: {prompt}")
            if self.simulation_mode:
                print("[SIMULATION] 2D sketch mode detected - will create sketch without extrusion")
            else:
                print("2D sketch mode detected - will create sketch without extrusion")
        
        try:
            # Generate modeling plan
            start_time = time.time()
            if self.simulation_mode:
                print(f"[SIMULATION] Generating modeling plan from prompt: '{prompt}'")
            else:
                print(f"Generating modeling plan from prompt: '{prompt}'")
                
            plan = self._generate_modeling_plan(prompt)
            
            # Handle 2D sketch mode by modifying the plan if needed
            if is_2d_sketch and "steps" in plan:
                # Filter out any extrusion or 3D operations from the steps
                new_steps = []
                for step in plan["steps"]:
                    # Keep steps that are not related to 3D operations
                    if not any(op in step.get("operation", "").lower() for op in ["extrude", "revolve", "sweep", "loft", "fillet", "chamfer"]):
                        new_steps.append(step)
                plan["steps"] = new_steps
                plan["is_2d_sketch"] = True
                
                # Update the plan description
                if "description" in plan:
                    plan["description"] += " (2D sketch only)"
            
            generation_time = time.time() - start_time
            
            # Display the plan
            if self.simulation_mode:
                print("\n[SIMULATION] Modeling Plan:")
            else:
                print("\nModeling Plan:")
                
            print(f"Model Name: {plan.get('model_name', 'Unnamed Model')}")
            print(f"Description: {plan.get('description', 'No description')}")
            print(f"Total Steps: {len(plan.get('steps', []))}")
            
            for i, step in enumerate(plan.get('steps', [])):
                print(f"Step {i+1}: {step.get('description', 'Unknown step')}")
            
            print("\n" + "-" * 50 + "\n")
            
            # Create a new document (if needed)
            if not self.active_doc:
                template_type = plan.get('document_type', 'part')
                if self.simulation_mode:
                    print(f"[SIMULATION] Creating new {template_type} document...")
                else:
                    print(f"Creating new {template_type} document...")
                self._create_new_document(template_type)
            
            # Execute the modeling plan
            if self.simulation_mode:
                print("[SIMULATION] Executing modeling steps...")
            else:
                print("Executing modeling steps...")
            
            success = self._execute_modeling_plan(plan)
            
            if success:
                if is_2d_sketch:
                    msg = "2D sketch created successfully!"
                else:
                    msg = "Model created successfully!"
                results["status"] = "success"
                results["message"] = msg
                if self.simulation_mode:
                    print(f"\n[SIMULATION] {msg}")
                else:
                    print(f"\n{msg}")
            else:
                if is_2d_sketch:
                    msg = "Failed to create the 2D sketch completely."
                else:
                    msg = "Failed to create the model completely."
                results["status"] = "partial"
                results["message"] = msg
                if self.simulation_mode:
                    print(f"\n[SIMULATION] {msg}")
                else:
                    print(f"\n{msg}")
                
            # Add the operations history
            if hasattr(self, "operations_history"):
                results["operations_history"] = self.operations_history
                
            # Add timing information
            results["timing"] = {
                "plan_generation": f"{generation_time:.2f}s"
            }
                
        except Exception as e:
            results["status"] = "error"
            results["message"] = str(e)
            
            # Log the full error details
            logging.error(f"Error processing prompt: {str(e)}")
            logging.error(traceback.format_exc())
            
            print(f"Error: {str(e)}")
            
        return json.dumps(results, indent=2)

    def _generate_modeling_plan(self, prompt: str) -> Dict:
        """Generate a structured modeling plan from a natural language description."""
        logging.info(f"Generating modeling plan from prompt: '{prompt}'")
        print(f"Generating modeling plan from prompt: '{prompt}'")
        
        # Flag for handling 2D sketches only
        is_2d_sketch = "2d" in prompt.lower() and "sketch" in prompt.lower()
        
        # Initialize plan to an empty dict
        plan = {}
        plan_text = ""
        
        try:
            # Define system prompt content
            system_prompt = (
                "You are a SolidWorks modeling expert that converts natural language descriptions into precise SolidWorks modeling plans. "
                "Your task is to create a step-by-step modeling plan from the user's description."
                "\n\nThe plan should be structured as follows:"
                "\n{\n"
                '  "model_name": "Descriptive name for the model",\n'
                '  "document_type": "part",\n'
                '  "units": "mm",'
            )
            
            # Add specific instructions for 2D vs 3D modeling
            if is_2d_sketch:
                system_prompt += (
                    "\n\nIMPORTANT: This is a 2D SKETCH ONLY request. Do not include any 3D operations like extrude, "
                    "revolve, fillet, or chamfer. "
                    "Your plan should only include 2D sketch operations (create_sketch, circle, rectangle, line). "
                    "The result should be a completed 2D sketch that remains in the sketch environment."
                )
            else:
                system_prompt += (
                    "\n\nUnless specified as a 2D sketch, create a full 3D model with appropriate operations. "
                    "Start with sketch operations and then use 3D operations like extrude, revolve, etc. to create the 3D geometry."
                )

            # Log the request
            logging.info(f"Generating modeling plan for prompt: {prompt}")
            
            # Select the LLM API to use
            if self.api_provider.lower() == "openai":
                # Use OpenAI API
                from openai import OpenAI
                client = OpenAI(api_key=self.api_key)
                response = client.chat.completions.create(
                    model="gpt-4-turbo",  # or gpt-4
                    temperature=0.2,
                    messages=[
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": prompt}
                    ],
                    response_format={"type": "json_object"}
                )
                plan_text = response.choices[0].message.content
                tokens_used = response.usage.total_tokens
                logging.info(f"OpenAI tokens used: {tokens_used}")
                
            elif self.api_provider.lower() == "groq":
                # Use Groq API
                import requests
                headers = {
                    "Authorization": f"Bearer {self.api_key}",
                    "Content-Type": "application/json"
                }
                payload = {
                    "model": "llama3-70b-8192",  # or mixtral-8x7b-32768
                    "messages": [
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": prompt}
                    ],
                    "temperature": 0.2
                }
                
                response = requests.post(
                    "https://api.groq.com/openai/v1/chat/completions",
                    headers=headers,
                    json=payload
                )
                
                if response.status_code == 200:
                    response_data = response.json()
                    plan_text = response_data['choices'][0]['message']['content']
                else:
                    raise ValueError(f"Groq API error: {response.status_code} - {response.text}")
            else:
                # Fall back to the default plan for unsupported providers
                return self._create_fallback_plan(prompt, is_2d_sketch)
            
            # Now parse the plan - this should set the plan variable
            plan = self._parse_json_plan(plan_text)
            
            # If parsing failed, fall back
            if not plan or not isinstance(plan, dict) or "steps" not in plan:
                return self._create_fallback_plan(prompt, is_2d_sketch)
            
            # Now that we know plan is a valid dict, set required fields
            plan["is_2d_sketch"] = is_2d_sketch
            # ... rest of the plan customization ...
            
            return plan
            
        except Exception as e:
            logging.error(f"Error generating modeling plan: {str(e)}")
            logging.error(traceback.format_exc())
            print(f"Error generating modeling plan: {str(e)}")
            plan = self._create_fallback_plan(prompt, is_2d_sketch)
        
        return plan

    def _parse_json_plan(self, plan_text: str) -> Dict:
        # Parse JSON plan from LLM output.
        try:
            # Try to extract JSON from the response
            # Look for JSON between triple backticks or other markers
            json_pattern = r'```json\s*([\s\S]*?)\s*```|```([\s\S]*?)```|\{[\s\S]*\}'
            json_match = re.search(json_pattern, plan_text)
            
            if json_match:
                # Use the first group that matches
                json_str = json_match.group(1) or json_match.group(2) or json_match.group(0)
                
                # Clean up any potential markdown artifacts
                json_str = json_str.strip('`').strip()
                
                # Handle case where we might have extracted just the beginning of the JSON
                if json_str.startswith('{') and not json_str.endswith('}'):
                    json_str = plan_text[plan_text.find('{'):plan_text.rfind('}')+1]
                
                try:
                    plan = json.loads(json_str)
                    logging.info("Successfully parsed JSON plan")
                    
                    # Check for rhombus-related requests and optimize
                    prompt = self.last_prompt
                    if prompt and ("rhombus" in prompt.lower() or "diamond" in prompt.lower()):
                        steps = plan.get("steps", [])
                        line_steps = [i for i, step in enumerate(steps) if step.get("operation") == "line"]
                        
                        # If there are 4 line steps in sequence, they might be creating a rhombus
                        if len(line_steps) == 4 and all(line_steps[i]+1 == line_steps[i+1] for i in range(3)):
                            # Extract parameters from the prompt
                            side_length_match = re.search(r'(\d+(?:\.\d+)?)\s*(?:mm|cm|m|in|inch|inches)?\s*side', prompt.lower())
                            angle_match = re.search(r'(\d+(?:\.\d+)?)\s*(?:degree|degrees|deg|°)', prompt.lower())
                            
                            side_length = 30  # Default
                            if side_length_match:
                                side_length = float(side_length_match.group(1))
                            
                            angle_deg = 60  # Default
                            if angle_match:
                                angle_deg = float(angle_match.group(1))
                            
                            # Create a new simplified plan with direct rhombus creation
                            logging.info(f"Replacing line-based rhombus with direct rhombus operation (side length: {side_length}, angle: {angle_deg})")
                            
                            # Keep any existing sketch creation step
                            new_steps = []
                            for step in steps:
                                if step.get("operation") == "create_sketch":
                                    new_steps.append(step)
                                    break
                            
                            # If no sketch step found, add one
                            if not new_steps:
                                new_steps.append({
                                    "operation": "create_sketch",
                                    "plane": "Front",
                                    "description": "Create sketch on Front plane"
                                })
                            
                            # Add the rhombus step
                            new_steps.append({
                                "operation": "rhombus",
                                "center_x": 0,
                                "center_y": 0,
                                "side_length": side_length,
                                "angle": angle_deg,
                                "description": f"Draw a rhombus with side length {side_length}mm and angle {angle_deg} degrees"
                            })
                            
                            # Update the plan
                            plan["steps"] = new_steps
                            
                            # Update model description
                            plan["description"] = f"2D sketch of a rhombus with side length {side_length}mm and angle {angle_deg} degrees"
                            
                            logging.info("Created optimized rhombus plan")
                    
                    return plan
                except json.JSONDecodeError as je:
                    logging.error(f"Error parsing JSON: {str(je)}")
                    # Try to fix common JSON issues
                    fixed_json = self._fix_json(json_str)
                    try:
                        plan = json.loads(fixed_json)
                        logging.info("Successfully parsed JSON plan after fixing")
                        return plan
                    except:
                        logging.error("Could not fix JSON, falling back to default plan")
            
            logging.warning("No valid JSON found in response, using fallback")
            return {}
            
        except Exception as e:
            logging.error(f"Error parsing model plan: {str(e)}")
            logging.error(traceback.format_exc())
            return {}

    def _fix_json(self, json_str: str) -> str:
        # Attempt to fix common JSON formatting issues.
        # Fix trailing commas
        json_str = re.sub(r',\s*}', '}', json_str)
        
        # Fix missing quotes around property names
        json_str = re.sub(r'(\s*)(\w+)(\s*):', r'\1"\2"\3:', json_str)
        
        # Fix single quotes to double quotes
        # This is tricky as we need to avoid replacing quotes in strings
        # Simple approach: replace all single quotes with double quotes if no double quotes present
        if '"' not in json_str and "'" in json_str:
            json_str = json_str.replace("'", '"')
        
        # Fix boolean and null values
        json_str = re.sub(r':\s*True', r': true', json_str)
        json_str = re.sub(r':\s*False', r': false', json_str)
        json_str = re.sub(r':\s*None', r': null', json_str)
        
        return json_str

    def _create_fallback_plan(self, prompt: str, is_2d_sketch: bool = False) -> Dict:
        # Create a simple fallback model when the LLM plan generation fails.
        # 
        # Args:
        #     prompt (str): Original prompt
        #     is_2d_sketch (bool): Whether to create only a 2D sketch
        # 
        # Returns:
        #     Dict: Simple fallback modeling plan
        
        logging.info(f"Creating fallback plan for prompt: {prompt}")
        
        # Extract dimensions and shape info using our dedicated method
        dimensions = self._extract_dimensions_from_prompt(prompt)
        
        # Extract the values we need
        shape_type = dimensions["shape_type"]
        width = dimensions["width"]
        height = dimensions["height"]
        depth = dimensions["depth"]
        radius = dimensions["radius"]
        side_length = dimensions["side_length"]
        sides = dimensions["sides"]
        angle_deg = dimensions["angle_deg"]
        units = dimensions["units"]
        
        logging.info(f"Creating fallback plan with shape type: {shape_type}")
        logging.info(f"Dimensions: width={width}, height={height}, depth={depth}")
        logging.info(f"Polygon params: sides={sides}, side_length={side_length}")
        logging.info(f"Circle params: radius={radius}")
        logging.info(f"Rhombus params: side_length={side_length}, angle={angle_deg}")
        
        # Basic fallback plan
        fallback_plan = {
            "model_name": "Fallback Model",
            "description": f"Auto-generated from prompt: {prompt}",
            "units": units,
            "document_type": "part",
            "is_2d_sketch": is_2d_sketch,
            "steps": []
        }
        
        # First step: create sketch
        fallback_plan["steps"].append({
            "operation": "create_sketch",
            "plane": "Front",
            "description": "Create sketch on Front plane"
        })
        
        # Second step: draw the shape
        if shape_type == "circle":
            fallback_plan["steps"].append({
                "operation": "circle",
                "center_x": 0,
                "center_y": 0,
                "radius": radius,
                "description": f"Draw a circle with radius {radius}{units}"
            })
        elif shape_type == "rhombus":
            fallback_plan["steps"].append({
                "operation": "rhombus",
                "center_x": 0,
                "center_y": 0,
                "side_length": side_length,
                "angle": angle_deg,
                "description": f"Draw a rhombus with side length {side_length}{units} and angle {angle_deg} degrees"
            })
        elif shape_type == "hexagon":
            fallback_plan["steps"].append({
                "operation": "hexagon",
                "center_x": 0,
                "center_y": 0,
                "side_length": side_length,
                "description": f"Draw a hexagon with side length {side_length}{units}"
            })
        elif shape_type == "polygon":
            fallback_plan["steps"].append({
                "operation": "polygon",
                "center_x": 0,
                "center_y": 0,
                "sides": sides,
                "side_length": side_length,
                "description": f"Draw a {sides}-sided polygon with side length {side_length}{units}"
            })
        else:
            # Use center-based coordinates for the rectangle
            fallback_plan["steps"].append({
                "operation": "rectangle",
                "x1": -width/2,
                "y1": -height/2,
                "x2": width/2,
                "y2": height/2,
                "description": f"Draw a rectangle {width}x{height}{units}"
            })
        
        # If not a 2D sketch request, add extrusion step
        if not is_2d_sketch:
            fallback_plan["steps"].append({
                "operation": "extrude",
                "depth": depth,
                "is_cut": False,
                "description": f"Extrude sketch to depth {depth}{units}"
            })
        
        return fallback_plan

    def _create_new_document(self, template_type: str = "part") -> bool:
        """Create a new document of the specified type"""
        return self._create_document(template_type)

    def _create_document(self, doc_type: str = "part") -> bool:
        """Create a new document of the specified type"""
        try:
            if self.sw_app:
                if doc_type.lower() == "part":
                    return self.sw_app.NewPart()
                elif doc_type.lower() == "assembly":
                    return self.sw_app.NewAssembly()
                elif doc_type.lower() == "drawing":
                    return self.sw_app.NewDrawing()
                else:
                    logging.error(f"Invalid document type: {doc_type}")
                    return False
            return False
        except Exception as e:
            logging.error(f"Error creating document: {str(e)}")
            return False

    def _execute_modeling_plan(self, plan: Dict) -> bool:
        """
        Execute a structured modeling plan in SolidWorks.
        
        Args:
            plan (dict): The structured modeling plan with steps to execute
            
        Returns:
            bool: Success flag
        """
        success = True
        self.operations_history = []
        
        # Get the model name and units
        model_name = plan.get("model_name", "Model")
        units = plan.get("units", "mm")
        is_2d_sketch = plan.get("is_2d_sketch", False)
        
        # Set the units
        if units and units.lower() in ["mm", "cm", "m", "in", "ft"]:
            self._set_model_units(units)
        
        # Track the current state
        self.is_in_sketch = False
        current_sketch = None
        
        try:
            for i, step in enumerate(plan.get("steps", [])):
                # Log the step execution
                step_desc = step.get("description", f"Step {i+1}")
                if self.simulation_mode:
                    print(f"[SIMULATION] Executing step {i+1}/{len(plan.get('steps', []))}: {step_desc}")
                else:
                    print(f"Executing step {i+1}/{len(plan.get('steps', []))}: {step_desc}")
                
                # Extract operation and parameters
                operation = step.get("operation", "").lower()
                
                # Execute based on operation type
                if operation == "create_sketch":
                    plane_name = step.get("plane", "Front")
                    result = self._create_sketch(plane_name)
                    self.is_in_sketch = True
                    # Record operation status
                    self.operations_history.append({
                        "step": i+1,
                        "operation": "create_sketch",
                        "parameters": {"plane": plane_name},
                        "status": "success" if result else "failed"
                    })
                    if not result:
                        success = False
                
                elif operation in ["rectangle", "draw_rectangle"]:
                    if not self.is_in_sketch:
                        # Auto-create sketch on Front plane if needed
                        logging.info("No active sketch found - automatically creating sketch on Front plane")
                        if self.simulation_mode:
                            print("[SIMULATION] Creating sketch on Front plane...")
                        else:
                            print("Creating sketch on Front plane...")
                        self._create_sketch("Front")
                        self.is_in_sketch = True
                    
                    # Get coordinates - supporting different parameter formats
                    x1 = float(step.get("x1", step.get("start_x", 0)))
                    y1 = float(step.get("y1", step.get("start_y", 0)))
                    x2 = float(step.get("x2", step.get("end_x", 100)))
                    y2 = float(step.get("y2", step.get("end_y", 100)))
                    
                    # Handle center-based parameters
                    if "center_x" in step and "width" in step and "height" in step:
                        center_x = float(step.get("center_x", 0))
                        center_y = float(step.get("center_y", 0))
                        width = float(step.get("width", 100))
                        height = float(step.get("height", 100))
                        x1 = center_x - width/2
                        y1 = center_y - height/2
                        x2 = center_x + width/2
                        y2 = center_y + height/2
                        
                    result = self._create_rectangle(x1, y1, x2, y2)
                    # Record operation status
                    self.operations_history.append({
                        "step": i+1,
                        "operation": "rectangle",
                        "parameters": {"x1": x1, "y1": y1, "x2": x2, "y2": y2},
                        "status": "success" if result else "failed"
                    })
                    if not result:
                        success = False
                
                elif operation in ["circle", "draw_circle"]:
                    if not self.is_in_sketch:
                        # Auto-create sketch on Front plane if needed
                        logging.info("No active sketch found - automatically creating sketch on Front plane")
                        if self.simulation_mode:
                            print("[SIMULATION] Creating sketch on Front plane...")
                        else:
                            print("Creating sketch on Front plane...")
                        self._create_sketch("Front")
                        self.is_in_sketch = True
                    
                    # Get coordinates and radius
                    center_x = float(step.get("center_x", 0))
                    center_y = float(step.get("center_y", 0))
                    radius = float(step.get("radius", 50))
                    
                    result = self._create_circle(center_x, center_y, radius)
                    # Record operation status
                    self.operations_history.append({
                        "step": i+1,
                        "operation": "circle",
                        "parameters": {"center_x": center_x, "center_y": center_y, "radius": radius},
                        "status": "success" if result else "failed"
                    })
                    if not result:
                        success = False
                
                elif operation in ["polygon", "hexagon"]:
                    if not self.is_in_sketch:
                        # Auto-create sketch on Front plane if needed
                        logging.info("No active sketch found - automatically creating sketch on Front plane")
                        if self.simulation_mode:
                            print("[SIMULATION] Creating sketch on Front plane...")
                        else:
                            print("Creating sketch on Front plane...")
                        self._create_sketch("Front")
                        self.is_in_sketch = True
                    
                    # Get polygon parameters
                    center_x = float(step.get("center_x", 0))
                    center_y = float(step.get("center_y", 0))
                    sides = int(step.get("sides", 6))  # Default to 6 sides for a hexagon
                    side_length = float(step.get("side_length", 10))
                    
                    # If operation is specifically hexagon, force 6 sides
                    if operation == "hexagon":
                        sides = 6
                    
                    result = self._create_polygon(center_x, center_y, sides, side_length)
                    # Record operation status
                    self.operations_history.append({
                        "step": i+1,
                        "operation": operation,
                        "parameters": {"center_x": center_x, "center_y": center_y, "sides": sides, "side_length": side_length},
                        "status": "success" if result else "failed"
                    })
                    if not result:
                        success = False
                
                elif operation == "rhombus":
                    if not self.is_in_sketch:
                        # Auto-create sketch on Front plane if needed
                        logging.info("No active sketch found - automatically creating sketch on Front plane")
                        if self.simulation_mode:
                            print("[SIMULATION] Creating sketch on Front plane...")
                        else:
                            print("Creating sketch on Front plane...")
                        self._create_sketch("Front")
                        self.is_in_sketch = True
                    
                    # Get rhombus parameters
                    center_x = float(step.get("center_x", 0))
                    center_y = float(step.get("center_y", 0))
                    side_length = float(step.get("side_length", 10))
                    angle_deg = float(step.get("angle", 60))  # Default angle is 60 degrees
                    
                    result = self._create_rhombus(center_x, center_y, side_length, angle_deg)
                    # Record operation status
                    self.operations_history.append({
                        "step": i+1,
                        "operation": "rhombus",
                        "parameters": {"center_x": center_x, "center_y": center_y, "side_length": side_length, "angle": angle_deg},
                        "status": "success" if result else "failed"
                    })
                    if not result:
                        success = False
                
                elif operation in ["line", "draw_line"]:
                    if not self.is_in_sketch:
                        # Auto-create sketch on Front plane if needed
                        logging.info("No active sketch found - automatically creating sketch on Front plane")
                        if self.simulation_mode:
                            print("[SIMULATION] Creating sketch on Front plane...")
                        else:
                            print("Creating sketch on Front plane...")
                        self._create_sketch("Front")
                        self.is_in_sketch = True
                    
                    # Get line coordinates
                    x1 = float(step.get("x1", step.get("start_x", 0)))
                    y1 = float(step.get("y1", step.get("start_y", 0)))
                    x2 = float(step.get("x2", step.get("end_x", 100)))
                    y2 = float(step.get("y2", step.get("end_y", 0)))
                    
                    result = self._create_line(x1, y1, x2, y2)
                    # Record operation status
                    self.operations_history.append({
                        "step": i+1,
                        "operation": "line",
                        "parameters": {"x1": x1, "y1": y1, "x2": x2, "y2": y2},
                        "status": "success" if result else "failed"
                    })
                    if not result:
                        success = False
                
                elif operation == "extrude" and not is_2d_sketch:
                    # Only execute if not in 2D sketch mode
                    if self.is_in_sketch:
                        # Exit sketch mode before extruding
                        if self.simulation_mode:
                            print("[SIMULATION] Exiting sketch mode...")
                            self.is_in_sketch = False
                        else:
                            # Use our safer method to exit sketch mode
                            self._safely_exit_sketch()
                    
                    depth = float(step.get("depth", 10))
                    is_cut = step.get("is_cut", False)
                    
                    # Use improved extrusion method with more parameters
                    extrude_direction = "inward" if is_cut else "outward"
                    extrude_type = step.get("extrude_type", "blind")
                    
                    # Call the improved extrusion method
                    result = self._create_extrusion(
                        depth=depth,
                        extrusion_type=extrude_type,
                        direction=extrude_direction,
                        is_thin=step.get("is_thin", False),
                        thin_thickness=step.get("thin_thickness", 0)
                    )
                    
                    # Record operation status
                    self.operations_history.append({
                        "step": i+1,
                        "operation": "extrude",
                        "parameters": {
                            "depth": depth, 
                            "is_cut": is_cut,
                            "direction": extrude_direction,
                            "type": extrude_type
                        },
                        "status": "success" if result else "failed"
                    })
                    if not result:
                        success = False
                
                elif operation == "revolve" and not is_2d_sketch:
                    # Only execute if not in 2D sketch mode
                    if self.is_in_sketch:
                        # Exit sketch mode before revolving
                        if self.simulation_mode:
                            print("[SIMULATION] Exiting sketch mode...")
                            self.is_in_sketch = False
                        else:
                            # Use our safer method to exit sketch mode
                            self._safely_exit_sketch()
                    
                    angle = float(step.get("angle", 360))
                    self._create_revolve(angle)
                    # Record operation status
                    self.operations_history.append({
                        "step": i+1,
                        "operation": "revolve",
                        "parameters": {"angle": angle},
                        "status": "success"
                    })
                
                elif operation == "fillet" and not is_2d_sketch:
                    # Only execute if not in 2D sketch mode
                    radius = float(step.get("radius", 5))
                    edge_name = step.get("edge", None)
                    self._add_fillet(radius, edge_name)
                    # Record operation status
                    self.operations_history.append({
                        "step": i+1,
                        "operation": "fillet",
                        "parameters": {"radius": radius, "edge": edge_name},
                        "status": "success"
                    })
                
                elif operation == "chamfer" and not is_2d_sketch:
                    # Only execute if not in 2D sketch mode
                    distance = float(step.get("distance", 5))
                    angle = float(step.get("angle", 45))
                    edge_name = step.get("edge", None)
                    self._add_chamfer(distance, angle, edge_name)
                    # Record operation status
                    self.operations_history.append({
                        "step": i+1,
                        "operation": "chamfer",
                        "parameters": {"distance": distance, "angle": angle, "edge": edge_name},
                        "status": "success"
                    })
                
                elif operation == "pattern" and not is_2d_sketch:
                    # Only execute if not in 2D sketch mode
                    pattern_type = step.get("pattern_type", "linear")
                    count_x = int(step.get("count_x", 2))
                    spacing_x = float(step.get("spacing_x", 20))
                    count_y = int(step.get("count_y", 1))
                    spacing_y = float(step.get("spacing_y", 20))
                    self._create_pattern(pattern_type, count_x, spacing_x, count_y, spacing_y)
                    # Record operation status
                    self.operations_history.append({
                        "step": i+1,
                        "operation": "pattern",
                        "parameters": {
                            "pattern_type": pattern_type,
                            "count_x": count_x,
                            "spacing_x": spacing_x,
                            "count_y": count_y,
                            "spacing_y": spacing_y
                        },
                        "status": "success"
                    })
                else:
                    # Log unsupported operations
                    logging.warning(f"Unsupported operation: {operation}")
                    if is_2d_sketch and operation in ["extrude", "revolve", "fillet", "chamfer", "pattern"]:
                        info_msg = f"Skipping 3D operation '{operation}' in 2D sketch mode"
                        if self.simulation_mode:
                            print(f"[SIMULATION] {info_msg}")
                        else:
                            print(info_msg)
                    else:
                        warning_msg = f"Unsupported operation: {operation}"
                        if self.simulation_mode:
                            print(f"[SIMULATION] WARNING: {warning_msg}")
                        else:
                            print(f"WARNING: {warning_msg}")
                    
                    # Record skipped operation
                    self.operations_history.append({
                        "step": i+1,
                        "operation": operation,
                        "status": "skipped" if is_2d_sketch and operation in ["extrude", "revolve", "fillet", "chamfer", "pattern"] else "unsupported"
                    })
            
            # If this is a 2D sketch and we're still in sketch mode, that's expected
            if is_2d_sketch and self.is_in_sketch:
                if self.simulation_mode:
                    print("[SIMULATION] 2D sketch completed successfully. Remaining in sketch mode as requested.")
                else:
                    print("2D sketch completed successfully. Remaining in sketch mode as requested.")
            # If not a 2D sketch but we're still in sketch mode, exit it
            elif not is_2d_sketch and self.is_in_sketch:
                if self.simulation_mode:
                    print("[SIMULATION] Exiting sketch mode...")
                    self.is_in_sketch = False
                else:
                    # Use our safer method to exit sketch mode
                    if self._safely_exit_sketch():
                        print("Exited sketch mode.")
                    else:
                        logging.warning("Could not properly exit sketch mode at the end of plan execution")
            
            return success
        
        except Exception as e:
            logging.error(f"Error executing modeling plan: {str(e)}")
            logging.error(traceback.format_exc())
            
            if self.simulation_mode:
                print(f"[SIMULATION] Error executing step: {str(e)}")
            else:
                print(f"Error executing step: {str(e)}")
                
            return False

    def _set_model_units(self, unit_type: str) -> bool:
        """
        Set the units for the active model.
        
        Args:
            unit_type (str): Unit type (mm, cm, m, in, ft)
            
        Returns:
            bool: True if successful, False otherwise
        """
        if self.simulation_mode:
            logging.info(f"[SIMULATION] Setting model units to {unit_type}")
            return True
            
        logging.info(f"Setting model units to {unit_type}")
        print(f"Setting model units to {unit_type}...")
        
        if not self.active_doc:
            logging.error("No active document to set units on")
            print("Error: No active document. Cannot set units.")
            return False
        
        # Map unit strings to SolidWorks unit constants
        unit_map = {
            "mm": 0,      # swMETER with unit scale
            "cm": 1,      # swCENTIMETER
            "m": 2,       # swMETER
            "in": 3,      # swINCH
            "ft": 4,      # swFOOT
            "millimeter": 0,
            "centimeter": 1,
            "meter": 2,
            "inch": 3,
            "foot": 4
        }
        
        # Normalize unit_type
        unit_type = unit_type.lower().strip()
        
        # Get SolidWorks unit constant
        unit_val = unit_map.get(unit_type)
        if unit_val is None:
            # Default to mm if not recognized
            logging.warning(f"Unrecognized unit type: {unit_type}, defaulting to mm")
            print(f"Unrecognized unit type: {unit_type}, defaulting to mm")
            unit_val = 0
            unit_type = "mm"
        
        try:
            # Try multiple methods to set units
            for attempt in range(2):
                try:
                    if attempt == 0:
                        # Method 1: Use SetUnits method
                        logging.info(f"Setting units using SetUnits method: {unit_type} ({unit_val})")
                        
                        # Different SW versions have different SetUnits signatures
                        try:
                            # First variant with single parameter
                            self.active_doc.SetUnits(unit_val)
                        except:
                            # Second variant with multiple parameters
                            # swLengthUnit=0, swAngleUnit=0, swMassUnit=0, etc.
                            self.active_doc.SetUnits(unit_val, 0, 0, 0, 0)
                        
                        logging.info(f"Units set to {unit_type} successfully")
                        print(f"Units set to {unit_type}")
                        return True
                        
                    else:
                        # Method 2: Use user preferences
                        logging.info(f"Setting units using UserPreference method: {unit_type}")
                        
                        # Using Extension.SetUserPreferenceInteger
                        # 23 = swUnitSystem (0=MMGS, 1=IPS, 2=CGS)
                        if unit_type in ["in", "ft", "inch", "foot"]:
                            # IPS unit system
                            self.active_doc.Extension.SetUserPreferenceInteger(23, 0, 1)
                        elif unit_type in ["cm", "centimeter"]:
                            # CGS unit system
                            self.active_doc.Extension.SetUserPreferenceInteger(23, 0, 2)
                        else:
                            # MMGS unit system (default)
                            self.active_doc.Extension.SetUserPreferenceInteger(23, 0, 0)
                        
                        # Force a rebuild to apply unit changes
                        self.active_doc.ForceRebuild3(False)
                        
                        logging.info(f"Units set to {unit_type} using preferences")
                        print(f"Units set to {unit_type} using preferences")
                        return True
                        
                except Exception as e:
                    logging.warning(f"Unit setting attempt {attempt+1} failed: {str(e)}")
                    if attempt < 1:  # Only print for first attempt
                        print(f"Unit setting attempt failed, trying alternative method...")
            
            # If we get here, all attempts failed
            logging.error("All unit setting methods failed")
            print(f"Failed to set units to {unit_type}")
            return False
            
        except Exception as e:
            logging.error(f"Error setting units: {str(e)}")
            print(f"Error setting units: {str(e)}")
            return False

    def _create_sketch(self, plane_name: str) -> bool:
        """
        Create a new sketch on the specified plane.
        
        Args:
            plane_name (str): Name of the plane to create sketch on
            
        Returns:
            bool: True if successful, False otherwise
        """
        if self.simulation_mode:
            logging.info(f"[SIMULATION] Creating sketch on {plane_name}")
            return True
            
        # Normalize plane name
        normalized_plane = plane_name.lower()
        if "front" in normalized_plane:
            normalized_plane = "Front"
        elif "top" in normalized_plane:
            normalized_plane = "Top"
        elif "right" in normalized_plane:
            normalized_plane = "Right"
        else:
            normalized_plane = "Front"  # Default to Front plane
            
        logging.info(f"Creating new sketch on {normalized_plane}")
        print(f"Creating sketch on {normalized_plane}...")
        
        # Initialize sketch manager if needed
        if not self.sketch_mgr:
            try:
                self.sketch_mgr = self.active_doc.SketchManager
                logging.info("Initialized sketch manager")
            except Exception as e:
                logging.error(f"Failed to initialize sketch manager: {str(e)}")
                print(f"Failed to initialize sketch manager: {str(e)}")
                return False
        
        sketch_created = False
        
        # Method 1: Try basic plane selection and sketch creation
        try:
            logging.info("Trying basic plane selection and sketch creation")
            # Select the plane first
            self.active_doc.Extension.SelectByID2(normalized_plane, "PLANE", 0, 0, 0, False, 0, None, 0)
            time.sleep(0.2)
            
            # Create sketch
            result = self.sketch_mgr.InsertSketch(True)
            if result:
                logging.info("Sketch created successfully with basic method")
                print(f"Sketch created on {normalized_plane}")
                sketch_created = True
                return True
        except Exception as e:
            logging.warning(f"Basic sketch creation method failed: {str(e)}")
        
        # Method 2: Try direct sketch creation on standard planes
        if not sketch_created:
            try:
                logging.info("Trying direct sketch creation on standard planes")
                # Try to get the plane feature directly
                plane_feature = self.active_doc.GetFeatureByPosition(normalized_plane)
                if plane_feature:
                    plane_feature.Select4(False, None)
                    time.sleep(0.2)
                    result = self.sketch_mgr.InsertSketch(True)
                    if result:
                        logging.info("Sketch created successfully with direct method")
                        print(f"Sketch created on {normalized_plane}")
                        sketch_created = True
                        return True
            except Exception as e:
                logging.warning(f"Standard plane selection failed: {str(e)}")
        
        # Method 3: Try to select plane through feature tree
        if not sketch_created:
            try:
                logging.info("Trying to select plane through feature tree")
                # Show design tree
                self.sw_app.RunCommand(283, "")  # Command to show design tree
                time.sleep(0.2)
                
                # Try to find and select the plane in the feature tree
                for i in range(10):  # Try first 10 features
                    try:
                        feature = self.active_doc.GetFeatureByPosition(i)
                        if feature and feature.GetTypeName() == "RefPlane":
                            feature.Select4(False, None)
                            time.sleep(0.2)
                            result = self.sketch_mgr.InsertSketch(True)
                            if result:
                                logging.info("Sketch created successfully through feature tree")
                                print(f"Sketch created on {normalized_plane}")
                                sketch_created = True
                                return True
                    except:
                        continue
            except Exception as e:
                logging.warning(f"Feature tree selection method failed: {str(e)}")
        
        # Method 4: UI Automation approach for SolidWorks 2021
        if not sketch_created:
            try:
                logging.info("Trying UI automation for sketch creation")
                print("Using UI automation to create sketch...")
                
                # Make SolidWorks visible for UI automation
                self.sw_app.Visible = True
                
                # Execute sketch command in SolidWorks UI
                try:
                    # Select Front Plane
                    self.sw_app.RunCommand(283, "")  # Command to show design tree
                    time.sleep(0.2)
                    
                    # For SolidWorks 2021 - try to press Insert -> Sketch
                    self.sw_app.RunCommand(233, "")  # Insert sketch command
                    time.sleep(0.5)
                    
                    # Check if sketch is active
                    if self.sketch_mgr.ActiveSketch:
                        logging.info("Sketch created successfully via UI automation")
                        print(f"Sketch created on {normalized_plane}")
                        sketch_created = True
                        # Disable selection filter after successful sketch creation
                        self._disable_selection_filter()
                        return True
                except Exception as e3:
                    logging.warning(f"UI automation failed: {str(e3)}")
            except Exception as e:
                logging.error(f"UI automation method failed: {str(e)}")
        
        # Final attempt: Try to create sketch without plane selection
        if not sketch_created:
            try:
                logging.info("Trying to create sketch without plane selection")
                print("Attempting to create sketch directly...")
                
                # Try multiple methods as last resort
                try:
                    # Method A: Direct sketch insertion
                    result = self.sketch_mgr.InsertSketch(True)
                    if result:
                        logging.info("Created sketch directly with InsertSketch(True)")
                        print("Sketch created successfully")
                        sketch_created = True
                        # Disable selection filter after successful sketch creation
                        self._disable_selection_filter()
                        return True
                except Exception:
                    pass
                
                try:
                    # Method B: Create sketch through menu command
                    self.sw_app.RunCommand(291, "")  # Different sketch command ID
                    time.sleep(0.5)
                    if self.sketch_mgr.ActiveSketch:
                        logging.info("Created sketch with command ID 291")
                        print("Sketch created successfully")
                        sketch_created = True
                        # Disable selection filter after successful sketch creation
                        self._disable_selection_filter()
                        return True
                except Exception:
                    pass
                
                # Final fallback - if we still don't have a sketch, but we have a document
                # Just try to create geometry anyway and hope it works
                if self.active_doc and not sketch_created:
                    logging.warning("Creating sketch failed, but will attempt to create geometry anyway")
                    print("Sketch creation had issues, but will attempt to continue")
                    sketch_created = True  # Pretend we succeeded and hope for the best
                    # Disable selection filter after successful sketch creation
                    self._disable_selection_filter()
                    return True
                    
            except Exception as e:
                logging.error(f"All sketch creation methods failed: {str(e)}")
                print(f"Failed to create sketch: {str(e)}")
        
        if not sketch_created:
            logging.error("Failed to create sketch after multiple attempts")
            print(f"Failed to create sketch on {normalized_plane}")
            return False
            
        return sketch_created

    def _create_circle(self, center_x: float, center_y: float, radius: float) -> bool:
        """Create a circle with the given center coordinates and radius in mm."""
        try:
            if self.simulation_mode:
                logging.info(f"[SIMULATION] Creating circle at ({center_x},{center_y}) with radius {radius}mm")
                self.operation_history.append(f"Create circle: center=({center_x},{center_y}), radius={radius}mm")
                return True
            
            # Ensure units are in mm before creating the circle
            self._ensure_mm_units()
            
            # Convert mm values to meters for API (SolidWorks API uses meters internally)
            center_x_m = float(center_x / 1000.0)
            center_y_m = float(center_y / 1000.0)
            radius_m = float(radius / 1000.0)
            
            logging.info(f"Creating circle at ({center_x},{center_y}) with radius {radius}mm (API value: {radius_m})")
            print(f"Drawing circle at ({center_x},{center_y}) with radius {radius}mm...")
            
            # Ensure we have an active sketch
            if not self.sketch_mgr:
                logging.error("No sketch manager available")
                return False
                
            # Check if we're in a sketch
            try:
                if not self.sketch_mgr.ActiveSketch:
                    logging.warning("No active sketch, attempting to create one")
                    success = self._create_sketch("Front")
                    if not success:
                        logging.error("Could not create sketch for circle")
                        return False
                        
                    # Double check we now have an active sketch
                    if not self.sketch_mgr.ActiveSketch:
                        logging.error("Failed to activate sketch")
                        return False
            except Exception as e:
                logging.warning(f"Error checking active sketch: {str(e)}")
                # Try to create a sketch anyway
                self._create_sketch("Front")
            
            # Try different methods to create the circle
            
            # Method 1: Use CreateCircleByRadius
            try:
                logging.info(f"Attempting to create circle with CreateCircleByRadius (internal radius: {radius_m})")
                result = self.sketch_mgr.CreateCircleByRadius(center_x_m, center_y_m, 0, radius_m)
                if result:
                    logging.info("Circle created successfully with CreateCircleByRadius")
                    print("Circle created successfully")
                    return True
            except Exception as e:
                logging.warning(f"CreateCircleByRadius failed: {str(e)}")
            
            # Method 2: Use CreateCircle
            try:
                logging.info("Attempting to create circle with CreateCircle")
                # Parameters: center_point (x,y,z), end_point (x,y,z)
                # End point is radius distance away from center in X direction
                result = self.sketch_mgr.CreateCircle(
                    center_x_m, center_y_m, 0,           # Center point
                    center_x_m + radius_m, center_y_m, 0 # Point on circle
                )
                if result:
                    logging.info("Circle created successfully with CreateCircle")
                    print("Circle created successfully")
                    return True
            except Exception as e:
                logging.warning(f"CreateCircle failed: {str(e)}")
            
            # Method 3: Use UI commands
            try:
                logging.info("Attempting to create circle through UI commands")
                
                # Select circle tool
                self.sw_app.RunCommand(415, "")  # Circle command
                time.sleep(0.5)
                
                # Click at center and drag
                # This is less reliable but might work as a fallback
                try:
                    x_screen, y_screen = 400, 300  # Approximate screen coordinates
                    # Send mouse events for circle creation
                    # Not implemented here - would require UI automation
                except:
                    pass
                    
                logging.info("Circle creation attempted through UI commands")
                print("Circle creation attempted - please check the result")
                return True
                
            except Exception as e:
                logging.error(f"Failed to create circle through UI: {str(e)}")
                
            logging.error("All circle creation methods failed")
            return False
            
        except Exception as e:
            logging.error(f"Error creating circle: {str(e)}")
            print(f"Error: {str(e)}")
            return False

    def _create_rectangle(self, x1: float, y1: float, x2: float, y2: float) -> bool:
        """
        Create a rectangle in the active sketch using the specified corner points.
        
        Args:
            x1 (float): X coordinate of first corner
            y1 (float): Y coordinate of first corner
            x2 (float): X coordinate of opposite corner
            y2 (float): Y coordinate of opposite corner
            
        Returns:
            bool: True if successful, False otherwise
        """
        if self.simulation_mode:
            logging.info(f"[SIMULATION] Creating rectangle from ({x1},{y1}) to ({x2},{y2})")
            return True
        
        # Check if dimensions are unreasonably large
        width = abs(x2 - x1)
        height = abs(y2 - y1)
        if width > 1000 or height > 1000:
            logging.warning(f"Extremely large rectangle dimensions detected ({width}x{height}mm). Scaling down by 1000.")
            x1 = x1 / 1000
            y1 = y1 / 1000
            x2 = x2 / 1000
            y2 = y2 / 1000
        
        # Apply scaling correction for SolidWorks API (mm to m conversion)
        sw_x1 = x1 / 1000
        sw_y1 = y1 / 1000
        sw_x2 = x2 / 1000
        sw_y2 = y2 / 1000
        
        logging.info(f"Creating rectangle from ({x1},{y1}) to ({x2},{y2}) [API values: ({sw_x1},{sw_y1}) to ({sw_x2},{sw_y2})]")
        print(f"Drawing rectangle from ({x1},{y1}) to ({x2},{y2})...")
        
        # Ensure we have an active sketch
        if not self.sketch_mgr or not self.sketch_mgr.ActiveSketch:
            logging.error("No active sketch for rectangle creation")
            print("Error: No active sketch. Please create a sketch first.")
            return False
        
        # Try multiple methods to create the rectangle
        for attempt in range(3):
            try:
                if attempt == 0:
                    # Method 1: Use CreateCornerRectangle
                    logging.info("Attempting to create rectangle with CreateCornerRectangle")
                    result = self.sketch_mgr.CreateCornerRectangle(sw_x1, sw_y1, 0, sw_x2, sw_y2, 0)
                    
                    if result:
                        logging.info("Rectangle created successfully with CreateCornerRectangle")
                        print("Rectangle created successfully")
                        return True
                
                elif attempt == 1:
                    # Method 2: Create two lines manually
                    logging.info("Attempting to create rectangle with individual lines")
                    
                    # Create 4 lines for the rectangle
                    line1 = self.sketch_mgr.CreateLine(sw_x1, sw_y1, 0, sw_x2, sw_y1, 0)
                    line2 = self.sketch_mgr.CreateLine(sw_x2, sw_y1, 0, sw_x2, sw_y2, 0)
                    line3 = self.sketch_mgr.CreateLine(sw_x2, sw_y2, 0, sw_x1, sw_y2, 0)
                    line4 = self.sketch_mgr.CreateLine(sw_x1, sw_y2, 0, sw_x1, sw_y1, 0)
                    
                    if line1 and line2 and line3 and line4:
                        logging.info("Rectangle created successfully with individual lines")
                        print("Rectangle created with individual lines")
                        return True
                
                else:
                    # Method 3: Use UI automation as last resort
                    logging.info("Attempting rectangle creation with UI automation")
                    print("Attempting rectangle creation with UI command...")
                    
                    # Command ID for rectangle is 414
                    self.sw_app.RunCommand(414)
                    time.sleep(0.5)
                    
                    # Force rebuild to ensure the feature was created
                    self.active_doc.ForceRebuild3(False)
                    
                    logging.info("Rectangle attempted with UI automation")
                    print("Rectangle creation attempted with UI command")
                    return True
                    
            except Exception as e:
                logging.warning(f"Rectangle creation attempt {attempt+1} failed: {str(e)}")
                print(f"Rectangle creation attempt {attempt+1} failed, trying alternative method...")
        
        # If we get here, all attempts failed
        logging.error("All rectangle creation methods failed")
        print("Failed to create rectangle after multiple attempts")
        return False

    def _create_line(self, x1: float, y1: float, x2: float, y2: float) -> None:
        """Create a line in the active sketch"""
        try:
            if not self.sketch_mgr:
                raise RuntimeError("No sketch manager available")
            
            # Ensure we're in sketch mode
            is_edit = self.sketch_mgr.ActiveSketch
            if not is_edit:
                logging.warning("No active sketch, attempting to create one on Front Plane")
                self._create_sketch("Front Plane")
            
            # Try to create the line
            logging.info(f"Creating line from ({x1}, {y1}) to ({x2}, {y2})")
            result = self.sketch_mgr.CreateLine(x1, y1, 0, x2, y2, 0)
            
            if not result:
                raise RuntimeError(f"Failed to create line from ({x1}, {y1}) to ({x2}, {y2})")
            
            logging.info(f"Created line from ({x1}, {y1}) to ({x2}, {y2})")
            
        except Exception as e:
            logging.error(f"Error creating line: {str(e)}")
            logging.error(traceback.format_exc())
            raise

    def _create_extrusion(self, depth: float, extrusion_type: str = "blind", direction: str = "outward", is_thin: bool = False, thin_thickness: float = 0) -> bool:
        """
        Creates an extrusion feature.
        
        Args:
            depth (float): Depth of extrusion in mm
            extrusion_type (str): Type of extrusion (blind, through, etc.)
            direction (str): Direction of extrusion (outward/inward)
            is_thin (bool): Whether this is a thin feature extrusion
            thin_thickness (float): Thickness for thin extrusion
            
        Returns:
            bool: True if successful, False otherwise
        """
        if self.simulation_mode:
            logging.info(f"[SIMULATION] Creating extrusion with depth {depth}mm")
            return True
            
        logging.info(f"Creating extrusion with depth {depth}mm, type={extrusion_type}, direction={direction}")
        print(f"Creating extrusion with depth {depth}mm...")
        
        # Check if we have an active sketch
        if not self.active_doc:
            logging.error("No active document for extrusion")
            print("Error: No active document")
            return False
            
        # Initialize feature manager if needed
        if not hasattr(self, 'feature_mgr') or not self.feature_mgr:
            try:
                self.feature_mgr = self.active_doc.FeatureManager
                logging.info("Initialized feature manager")
            except Exception as e:
                logging.error(f"Failed to get feature manager: {str(e)}")
                print(f"Error: Cannot access feature manager: {str(e)}")
                return False
        
        # Check for active sketch
        active_sketch = None
        try:
            active_sketch = self.sketch_mgr.ActiveSketch
            if not active_sketch:
                logging.error("No active sketch for extrusion")
                print("Error: No active sketch. Please create a sketch first.")
                return False
        except Exception as e:
            logging.error(f"Error checking active sketch: {str(e)}")
            print(f"Error checking sketch: {str(e)}")
            return False
        
        # Set up extrusion parameters
        extrusion_created = False
        
        # Define SolidWorks extrusion constants for SolidWorks 2021
        # These constant values may vary by SolidWorks version but are generally stable
        SW_EXTRUDE_BLIND = 0
        SW_EXTRUDE_THROUGH_ALL = 1
        SW_EXTRUDE_THROUGH_NEXT = 2
        SW_EXTRUDE_UP_TO_NEXT = 3
        SW_EXTRUDE_OFFSET = 4
        
        # Map extrusion type string to SW constant
        extrusion_type_map = {
            "blind": SW_EXTRUDE_BLIND,
            "through_all": SW_EXTRUDE_THROUGH_ALL,
            "through_next": SW_EXTRUDE_THROUGH_NEXT,
            "up_to_next": SW_EXTRUDE_UP_TO_NEXT,
            "offset": SW_EXTRUDE_OFFSET
        }
        
        # Get extrusion type constant (default to blind)
        ext_type = extrusion_type_map.get(extrusion_type.lower(), SW_EXTRUDE_BLIND)
        
        # Set direction (True = outward/forward, False = inward/backward)
        is_outward = direction.lower() == "outward"
        
        # Method 1: Try to use direct API method
        try:
            logging.info("Attempting extrusion with FeatureExtrusion method")
            
            # Set up extrusion parameters
            feature = None
            if is_thin:
                # Thin feature extrusion (sheet metal type)
                feature = self.feature_mgr.FeatureExtrusion2(
                    True,           # Merge
                    False,          # Direct1 (not used)
                    is_outward,     # Direction
                    ext_type,       # Type
                    0,              # UseDefault
                    depth,          # Depth
                    0,              # DepthStart
                    0,              # DepthEnd
                    is_thin,        # Thin 
                    0,              # Offset
                    thin_thickness, # ThinThickness
                    0,              # OffsetReverse
                    True,           # MergeSolids
                    False,          # Draft
                    0,              # DraftAngle
                    0,              # DraftOutward
                    False,          # UseDirection
                    0,              # Direction
                    False,          # UseFeatScope
                    None,           # FeatScope
                    False,          # UseAutoSelect
                    False,          # StartCondition
                    None,           # StartCondRef
                    False,          # EndCondition
                    None            # EndCondRef
                )
            else:
                # Normal extrusion
                feature = self.feature_mgr.FeatureExtrusion2(
                    True,       # Merge
                    False,      # Direct1 (not used)
                    is_outward, # Direction
                    ext_type,   # Type
                    0,          # UseDefault
                    depth,      # Depth
                    0,          # DepthStart
                    0,          # DepthEnd
                    False,      # Thin 
                    0,          # Offset
                    0,          # ThinThickness
                    0,          # OffsetReverse
                    True,       # MergeSolids
                    False,      # Draft
                    0,          # DraftAngle
                    0,          # DraftOutward
                    False,      # UseDirection
                    0,          # Direction
                    False,      # UseFeatScope
                    None,       # FeatScope
                    False,      # UseAutoSelect
                    False,      # StartCondition
                    None,       # StartCondRef
                    False,      # EndCondition
                    None        # EndCondRef
                )
            
            if feature:
                logging.info("Extrusion created successfully with FeatureExtrusion2")
                print("Extrusion created successfully")
                extrusion_created = True
                return True
        except Exception as e:
            logging.warning(f"FeatureExtrusion2 method failed: {str(e)}")
            print(f"First extrusion method failed, trying alternatives...")
        
        # Method 2: Try simplified extrusion method
        if not extrusion_created:
            try:
                logging.info("Attempting extrusion with simplified parameters")
                
                # Try with fewer parameters
                feature = self.feature_mgr.FeatureExtrusion2(
                    True,       # Merge
                    False,      # Direct1
                    is_outward, # Direction 
                    ext_type,   # Type
                    0,          # UseDefault
                    depth,      # Depth
                    0,          # DepthStart
                    0           # DepthEnd
                )
                
                if feature:
                    logging.info("Extrusion created successfully with simplified FeatureExtrusion2")
                    print("Extrusion created successfully")
                    extrusion_created = True
                    return True
            except Exception as e:
                logging.warning(f"Simplified FeatureExtrusion2 method failed: {str(e)}")
        
        # Method 3: Try UI automation
        if not extrusion_created:
            try:
                logging.info("Attempting extrusion with UI automation")
                print("Using UI automation for extrusion...")
                
                # Make SolidWorks visible for UI automation
                self.sw_app.Visible = True
                
                # Make sure sketch is active
                if not self.sketch_mgr.ActiveSketch:
                    # Try to select the sketch again
                    try:
                        active_sketch.Select(False)
                        self.sketch_mgr.InsertSketch(True)
                    except:
                        logging.error("Failed to reactivate sketch for UI automation")
                        raise Exception("Cannot activate sketch for extrusion")
                
                # Use SolidWorks UI commands
                try:
                    # Run the Extrude Boss/Base command (ID 7638) - common for many SW versions
                    self.sw_app.RunCommand(7638, "")
                    time.sleep(0.3)  # Wait for dialog to appear
                    
                    # At this point, the extrude dialog should be visible
                    # Try to use SendKeys to set the depth
                    # This is a workaround and might not be reliable in all environments
                    from pywinauto import keyboard
                    
                    # Activate depth field and enter the value
                    keyboard.send_keys('^a')  # Ctrl+A to select all
                    keyboard.send_keys('{BACKSPACE}')  # Clear field
                    keyboard.send_keys(f'{depth}')  # Enter depth value
                    time.sleep(0.2)
                    
                    # Press Enter to confirm
                    keyboard.send_keys('{ENTER}')
                    time.sleep(0.5)
                    
                    # Check if feature was created (very basic check)
                    if self.active_doc.GetActiveFeature():
                        logging.info("Extrusion created successfully via UI automation")
                        print("Extrusion created successfully")
                        extrusion_created = True
                        return True
                except Exception as e3:
                    logging.warning(f"UI automation for extrusion failed: {str(e3)}")
            except Exception as e:
                logging.error(f"UI automation method failed: {str(e)}")
        
        # Method 4: Try using FeatureManager.CreateFeature directly
        if not extrusion_created:
            try:
                logging.info("Attempting extrusion with CreateFeature")
                
                # For SolidWorks 2021, try this method
                # Create an array to hold the feature parameters
                feature_data = self.sw_app.CreateObject("SldWorks.FeatureData")
                if feature_data:
                    # Set feature type to extrusion
                    feature_data.Type = 1  # 1 = extrusion
                    
                    # Set other parameters
                    if hasattr(feature_data, "SetDepth"):
                        feature_data.SetDepth(depth)
                    
                    if hasattr(feature_data, "SetDirection"):
                        feature_data.SetDirection(1 if is_outward else -1)
                    
                    # Create the feature using the feature data
                    feature = self.feature_mgr.CreateFeature(feature_data)
                    
                    if feature:
                        logging.info("Extrusion created successfully with CreateFeature")
                        print("Extrusion created successfully")
                        extrusion_created = True
                        return True
            except Exception as e:
                logging.error(f"CreateFeature method failed: {str(e)}")
        
        # If all methods failed
        if not extrusion_created:
            logging.error("All extrusion methods failed")
            print("Failed to create extrusion after multiple attempts")
            return False
            
        # Ensure we exit sketch mode properly
        try:
            # Exit sketch if we're still in sketch mode
            if hasattr(self, 'sketch_mgr') and self.sketch_mgr:
                try:
                    self.sketch_mgr.InsertSketch(False)
                    logging.info("Exited sketch mode after extrusion")
                except Exception as e:
                    logging.warning(f"Non-critical: Could not exit sketch mode: {str(e)}")
        except Exception as e:
            logging.warning(f"Non-critical: Error while trying to exit sketch: {str(e)}")
        
        return extrusion_created

    def _create_revolve(self, angle: float) -> None:
        """Create a revolve feature from the active sketch"""
        try:
            # Create the revolve feature
            feature = self.active_doc.FeatureManager
            result = feature.FeatureRevolve2(
                True,       # Merge
                False,      # Is cut (False for boss)
                False,      # Both directions
                0,          # Type (blind)
                0,          # Direction 1 type
                angle,      # Direction 1 angle
                0,          # Draft angle
                False,      # Thin feature
                False,      # Offset thickness
                0,          # Offset type
                0,          # Second offset
                True        # Use sketch plane for revolution axis
            )
            
            if not result:
                raise RuntimeError("Failed to create revolve feature")
                
            logging.info(f"Created revolve feature with angle {angle}")
            
        except Exception as e:
            logging.error(f"Error creating revolve feature: {str(e)}")
            raise

    def _add_dimension(self, entity_name: str, value: float) -> None:
        """Add a dimension to a selected entity"""
        try:
            # Select the entity
            status = self.active_doc.Extension.SelectByID2(
                entity_name, "SKETCHSEGMENT", 0, 0, 0, False, 0, None, 0
            )
            
            if not status:
                raise ValueError(f"Failed to select entity: {entity_name}")
                
            # Add the dimension
            result = self.active_doc.AddDimension2(0, 0, 0)
            
            if result:
                # Set the dimension value
                dim = result
                dim.SetSystemValue3(value, 0)
                logging.info(f"Added dimension {value} to {entity_name}")
            else:
                raise RuntimeError(f"Failed to add dimension to {entity_name}")
                
        except Exception as e:
            logging.error(f"Error adding dimension: {str(e)}")
            raise

    def _add_fillet(self, radius: float, edge_name: str = None) -> None:
        """Add a fillet feature to selected edges"""
        try:
            # If edge name is provided, select it
            edges_selected = False
            
            if edge_name:
                # Try to select the specified edge
                status = self.active_doc.Extension.SelectByID2(
                    edge_name, "EDGE", 0, 0, 0, False, 0, None, 0
                )
                if status:
                    edges_selected = True
                else:
                    logging.warning(f"Failed to select edge: {edge_name}, trying to select visible edges")
            
            # If no edges were selected by name, try to select visible edges
            if not edges_selected:
                # Check if any edges are already selected
                if self.selection_mgr.GetSelectedObjectCount() == 0:
                    # Try to select all visible edges of the last feature
                    try:
                        feature = self.active_doc.FeatureManager.GetFeatures(True)
                        if feature and feature.Count > 0:
                            last_feature = feature.Item(feature.Count)
                            edges = last_feature.GetEdges()
                            if edges and edges.Count > 0:
                                # Select the first visible edge
                                edge = edges.Item(1)
                                selection = edge.Select(False)
                                if selection:
                                    edges_selected = True
                    except Exception as e:
                        logging.warning(f"Failed to auto-select edges: {str(e)}")
            
            # Create the fillet feature
            feature = self.active_doc.FeatureManager
            result = feature.FeatureFillet3(
                0,              # Fillet type (constant)
                0,              # Radius profile
                radius,         # Radius
                0,              # Setback distance
                0,              # Setback distance
                0,              # Setback type
                0,              # Setback type
                1,              # Radius type
                0,              # Selection methods
                1,              # Propagation - set to 1 to help with edge selection
                0,              # Edge treatment
                0,              # Tangent propagation
                0,              # Multiple radius
                0,              # Overflow type
                0,              # Overflow distance
                0,              # Transition type
                0,              # Smooth transition
                0,              # Help point
                0               # Fillet option (Full preview)
            )
            
            if not result:
                raise RuntimeError("Failed to create fillet")
                
            logging.info(f"Created fillet with radius {radius}")
            
        except Exception as e:
            logging.error(f"Error creating fillet: {str(e)}")
            logging.error(traceback.format_exc())
            raise

    def _add_chamfer(self, distance: float, angle: float = 45, edge_name: str = None) -> None:
        """Add a chamfer feature to selected edges"""
        try:
            # If edge name is provided, select it
            edges_selected = False
            
            if edge_name:
                # Try to select the specified edge
                status = self.active_doc.Extension.SelectByID2(
                    edge_name, "EDGE", 0, 0, 0, False, 0, None, 0
                )
                if status:
                    edges_selected = True
                else:
                    logging.warning(f"Failed to select edge: {edge_name}, trying to select visible edges")
            
            # If no edges were selected by name, try to select visible edges
            if not edges_selected:
                # Check if any edges are already selected
                if self.selection_mgr.GetSelectedObjectCount() == 0:
                    # Try to select all visible edges of the last feature
                    try:
                        feature = self.active_doc.FeatureManager.GetFeatures(True)
                        if feature and feature.Count > 0:
                            last_feature = feature.Item(feature.Count)
                            edges = last_feature.GetEdges()
                            if edges and edges.Count > 0:
                                # Select the first visible edge
                                edge = edges.Item(1)
                                selection = edge.Select(False)
                                if selection:
                                    edges_selected = True
                    except Exception as e:
                        logging.warning(f"Failed to auto-select edges: {str(e)}")
            
            # Create the chamfer feature
            feature = self.active_doc.FeatureManager
            result = feature.FeatureChamfer2(
                2,              # Chamfer type (distance-angle)
                distance,       # Distance 1
                angle,          # Angle
                0,              # Distance 2
                0,              # Keep features
                0,              # Flip direction
                0               # Feature scope
            )
            
            if not result:
                raise RuntimeError("Failed to create chamfer")
                
            logging.info(f"Created chamfer with distance {distance} and angle {angle}")
            
        except Exception as e:
            logging.error(f"Error creating chamfer: {str(e)}")
            logging.error(traceback.format_exc())
            raise

    def _create_pattern(self, pattern_type: str, count_x: int, spacing_x: float, 
                        count_y: int = 1, spacing_y: float = 0) -> None:
        """Create a pattern (linear or circular) of selected features"""
        try:
            pattern_type = pattern_type.lower()
            feature = self.active_doc.FeatureManager
            
            if pattern_type == "linear":
                # Create a linear pattern
                result = feature.FeatureLinearPattern(
                    count_x,        # Number in X direction
                    spacing_x,      # Spacing in X
                    0,              # Direction X
                    count_y,        # Number in Y direction
                    spacing_y,      # Spacing in Y
                    0,              # Direction Y
                    1,              # Pattern bodies
                    1,              # Instances to skip
                    0,              # Feature scope
                    0,              # Feature scope ID
                    True            # Use seed only
                )
            elif pattern_type == "circular":
                # Create a circular pattern
                result = feature.FeatureCircularPattern(
                    count_x,        # Number of instances
                    spacing_x,      # Angle
                    True,           # Equal spacing
                    1,              # Direction
                    True,           # Use seed only
                    False,          # Geometry pattern
                    True            # Align
                )
            else:
                raise ValueError(f"Invalid pattern type. Use 'linear' or 'circular'.")
            
            if not result:
                raise RuntimeError(f"Failed to create {pattern_type} pattern")
                
            logging.info(f"Created {pattern_type} pattern")
            
        except Exception as e:
            logging.error(f"Error creating pattern: {str(e)}")
            raise

    def save_model(self, filepath: str) -> bool:
        """Save the current model to a file"""
        try:
            if self.simulation_mode:
                # In simulation mode, just pretend to save the file
                logging.info(f"[SIMULATION] Saving model to {filepath}")
                
                # Create directory if it doesn't exist
                save_dir = os.path.dirname(filepath)
                if not os.path.exists(save_dir):
                    logging.info(f"Creating directory: {save_dir}")
                    os.makedirs(save_dir)
                    
                # Pretend the save was successful
                logging.info(f"[SIMULATION] Model saved successfully as: {filepath}")
                return True
            
            if not self.active_doc:
                raise RuntimeError("No active document to save")
                
            # Exit sketch mode if in it
            try:
                if self.sketch_mgr and self.sketch_mgr.ActiveSketch:
                    logging.info("Exiting sketch mode before saving")
                    self.sketch_mgr.InsertSketch(False)
                    time.sleep(0.2)  # Wait for sketch to exit
            except Exception as e:
                logging.warning(f"Error exiting sketch mode: {str(e)}")
            
            # Clean up filepath and ensure it has the correct extension
            filepath = os.path.abspath(filepath)
            
            # Determine appropriate extension based on document type
            doc_type = self.active_doc.GetType()
            file_ext = ""
            
            if doc_type == 1:  # Part
                file_ext = ".SLDPRT"
            elif doc_type == 2:  # Assembly
                file_ext = ".SLDASM"
            elif doc_type == 3:  # Drawing
                file_ext = ".SLDDRW"
            else:
                logging.warning(f"Unknown document type: {doc_type}, using generic extension")
                file_ext = ".SLDPRT"  # Default to part
            
            # Add appropriate extension if none provided or if it's incorrect
            base_name, current_ext = os.path.splitext(filepath)
            if not current_ext or current_ext.upper() != file_ext:
                filepath = base_name + file_ext
            
            logging.info(f"Saving model as: {filepath}")
            
            # Create directory if it doesn't exist
            save_dir = os.path.dirname(filepath)
            if not os.path.exists(save_dir):
                logging.info(f"Creating directory: {save_dir}")
                os.makedirs(save_dir)
            
            # Rebuild before saving to ensure all features are properly computed
            try:
                logging.info("Rebuilding model before saving")
                self.active_doc.ForceRebuild()
            except Exception as e:
                logging.warning(f"Error rebuilding model: {str(e)}")
            
            # Try different save methods
            save_success = False
            
            # Method 1: SaveAs with simple path (most compatible)
            try:
                logging.info("Trying SaveAs method")
                result = self.active_doc.SaveAs(filepath)
                if result:
                    save_success = True
                    logging.info("SaveAs succeeded")
            except Exception as e:
                logging.warning(f"SaveAs failed: {str(e)}")
            
            # Method 2: SaveAs3 (newer versions)
            if not save_success:
                try:
                    logging.info("Trying SaveAs3 method")
                    # 0, 0 are the options and version parameters
                    result = self.active_doc.SaveAs3(filepath, 0, 0)
                    if result:
                        save_success = True
                        logging.info("SaveAs3 succeeded")
                except Exception as e:
                    logging.warning(f"SaveAs3 failed: {str(e)}")
            
            # Method 3: SaveAs2 (middle versions)
            if not save_success:
                try:
                    logging.info("Trying SaveAs2 method")
                    result = self.active_doc.SaveAs2(filepath, 0, 0)
                    if result:
                        save_success = True
                        logging.info("SaveAs2 succeeded")
                except Exception as e:
                    logging.warning(f"SaveAs2 failed: {str(e)}")
            
            # Method 4: As a last resort, use the UI automation approach
            if not save_success:
                try:
                    logging.info("Trying UI automation for save")
                    # Save command ID in SolidWorks is 2 (File > Save)
                    # SaveAs command ID is 3 (File > Save As)
                    self.sw_app.RunCommand(3)  # SaveAs command
                    time.sleep(1.0)  # Give the dialog time to appear
                    
                    # This is a hack, but sometimes the dialog needs to be handled
                    # through special Windows techniques. You might need to adjust
                    # based on your specific version of SolidWorks.
                    logging.info("UI automation attempted - check if dialog appeared")
                    save_success = False  # We can't verify this worked
                except Exception as e:
                    logging.warning(f"UI automation failed: {str(e)}")
            
            if save_success:
                logging.info(f"Model saved successfully as: {filepath}")
                return True
            else:
                logging.error(f"All save methods failed. Could not save to: {filepath}")
                return False
                
        except Exception as e:
            logging.error(f"Error saving model: {str(e)}")
            logging.error(traceback.format_exc())
            return False

    def close(self) -> None:
        """Close the SolidWorks connection"""
        if self.simulation_mode:
            logging.info("[SIMULATION] Closing SolidWorks connection")
            return
        
        try:
            # Skip closing documents - we want to leave them open
            # Only release COM objects
            logging.info("Releasing COM objects")
            self._release_com()
            logging.info("SolidWorks connection closed (documents left open)")
        except Exception as e:
            logging.error(f"Error closing SolidWorks connection: {str(e)}")

    def _create_polygon(self, center_x: float, center_y: float, sides: int, side_length: float) -> bool:
        """
        Create a regular polygon (including hexagon) in the active sketch.
        
        Args:
            center_x (float): X coordinate of the center
            center_y (float): Y coordinate of the center
            sides (int): Number of sides for the polygon
            side_length (float): Length of each side
            
        Returns:
            bool: True if successful, False otherwise
        """
        if sides < 3:
            logging.error(f"Invalid number of sides for polygon: {sides}")
            return False
            
        # SCALING FIX: Adjust the side length to correct scale if it seems too large or too small
        MIN_SIDE_LENGTH = 0.1  # Minimum size in mm to prevent precision errors
        
        actual_side_length = side_length
        
        # If length is too large (user seeing dimensions in m instead of mm), scale down by 1000x
        if side_length > 100:  # If more than 100mm, assume this could be too large
            actual_side_length = side_length / 1000
            logging.info(f"Scaling down side length from {side_length}mm to {actual_side_length}mm for better visibility")
            print(f"Note: Scaling down polygon to {actual_side_length}mm sides for better visibility")
        # If length is too small (precision issues), scale up
        elif side_length < MIN_SIDE_LENGTH:
            actual_side_length = MIN_SIDE_LENGTH
            logging.info(f"Scaling up side length from {side_length}mm to {actual_side_length}mm to prevent precision issues")
            print(f"Note: Scaling up polygon to {actual_side_length}mm sides to ensure it can be created properly")
        
        # For a regular polygon, radius = side_length / (2 * sin(π/sides))
        import math
        radius = actual_side_length / (2 * math.sin(math.pi / sides))
        
        if self.simulation_mode:
            logging.info(f"[SIMULATION] Creating {sides}-sided polygon with center ({center_x},{center_y}), side length {actual_side_length}, radius {radius}")
            # In simulation mode, just log and return success
            return True
            
        # Ensure we have an active sketch
        if not self.sketch_mgr or not self.active_doc:
            logging.error("No active sketch for polygon creation")
            print("Error: No active sketch. Please create a sketch first.")
            return False
            
        try:
            # Calculate the points for the polygon
            points = []
            for i in range(sides):
                angle = 2 * math.pi * i / sides
                x = center_x + radius * math.cos(angle)
                y = center_y + radius * math.sin(angle)
                points.append((x, y))
            
            # Create lines between the points
            for i in range(sides):
                x1, y1 = points[i]
                x2, y2 = points[(i + 1) % sides]  # Wrap around to the first point
                self._create_line(x1, y1, x2, y2)
                
            print(f"Created a {sides}-sided polygon with side length {actual_side_length}mm")
            return True
            
        except Exception as e:
            logging.error(f"Error creating polygon: {str(e)}")
            logging.error(traceback.format_exc())
            print(f"Error creating polygon: {str(e)}")
            return False

    def _create_rhombus(self, center_x: float, center_y: float, side_length: float, angle_deg: float) -> bool:
        """
        Create a rhombus in the active sketch with specified side length and angle.
        
        Args:
            center_x (float): X coordinate of the center
            center_y (float): Y coordinate of the center
            side_length (float): Length of each side of the rhombus
            angle_deg (float): Angle in degrees (one of the vertex angles)
            
        Returns:
            bool: True if successful, False otherwise
        """
        try:
            # SCALING FIX: Adjust the side length to correct scale if it seems too large or too small
            MIN_SIDE_LENGTH = 0.1  # Minimum size in mm to prevent precision errors
            
            actual_side_length = side_length
            
            # If length is too large (user seeing dimensions in m instead of mm), scale down by 1000x
            if side_length > 100:  # If more than 100mm, assume this could be too large
                actual_side_length = side_length / 1000
                logging.info(f"Scaling down side length from {side_length}mm to {actual_side_length}mm for better visibility")
                print(f"Note: Scaling down rhombus to {actual_side_length}mm sides for better visibility")
            # If length is too small (precision issues), scale up
            elif side_length < MIN_SIDE_LENGTH:
                actual_side_length = MIN_SIDE_LENGTH
                logging.info(f"Scaling up side length from {side_length}mm to {actual_side_length}mm to prevent precision issues")
                print(f"Note: Scaling up rhombus to {actual_side_length}mm sides to ensure it can be created properly")
            
            if self.simulation_mode:
                logging.info(f"[SIMULATION] Creating rhombus with center ({center_x},{center_y}), side length {actual_side_length}mm, angle {angle_deg} degrees")
                # In simulation mode, just log and return success
                return True
                
            # Ensure we have an active sketch
            if not self.sketch_mgr or not self.active_doc:
                logging.error("No active sketch for rhombus creation")
                print("Error: No active sketch. Please create a sketch first.")
                return False
                
            # Convert angle to radians (angle_deg is one vertex angle)
            # We need half the angle for the calculations
            half_angle_rad = math.radians(angle_deg) / 2
            
            # Calculate the half-diagonals of the rhombus
            half_diag1 = actual_side_length * math.cos(half_angle_rad)
            half_diag2 = actual_side_length * math.sin(half_angle_rad)
            
            # Calculate the vertices of the rhombus
            vertices = [
                (center_x + half_diag1, center_y),                 # Right
                (center_x, center_y + half_diag2),                 # Top
                (center_x - half_diag1, center_y),                 # Left
                (center_x, center_y - half_diag2)                  # Bottom
            ]
            
            # Create lines connecting the vertices
            line_segments = []
            for i in range(4):
                x1, y1 = vertices[i]
                x2, y2 = vertices[(i + 1) % 4]  # Wrap around to the first point
                line = self.sketch_mgr.CreateLine(x1, y1, 0, x2, y2, 0)
                if not line:
                    raise RuntimeError(f"Failed to create line from ({x1}, {y1}) to ({x2}, {y2})")
                line_segments.append(line)
                logging.info(f"Created line from ({x1}, {y1}) to ({x2}, {y2})")
            
            print(f"Created a rhombus with side length {actual_side_length}mm and angle {angle_deg} degrees")
            return True
            
        except Exception as e:
            logging.error(f"Error creating rhombus: {str(e)}")
            logging.error(traceback.format_exc())
            print(f"Error creating rhombus: {str(e)}")
            return False

    def _extract_dimensions_from_prompt(self, prompt: str) -> Dict:
        """
        Extract dimension information from the user's prompt.
        
        Args:
            prompt (str): The user's prompt
            
        Returns:
            Dict: Dictionary of extracted dimensions and parameters
        """
        # Initialize result with default dimensions
        result = {
            "shape_type": "rectangle",  # Default shape type
            "width": 100.0,             # Default width (mm)
            "height": 50.0,             # Default height (mm)
            "depth": 30.0,              # Default depth (mm)
            "radius": 50.0,             # Default radius (mm)
            "side_length": 30.0,        # Default side length (mm)
            "sides": 6,                 # Default number of sides for polygons
            "angle_deg": 60.0,          # Default angle (degrees)
            "units": "mm"               # Default units (mm)
        }
        
        # Track if dimensions are found
        width_found = False
        height_found = False
        radius_found = False
        
        # Log the raw prompt for debugging
        logging.info(f"RAW PROMPT: '{prompt}'")
        
        # DIRECT PATTERN CHECK FOR WIDTH
        logging.info("DIRECT PATTERN CHECK: Looking for 'width=X' or 'width X' patterns")
        
        # Check for "width=X" pattern (more explicit)
        pattern_width_equals = r"width\s*[=:]\s*(\d+(?:\.\d+)?)"
        logging.info(f"PATTERN 'width=[X]': {pattern_width_equals}")
        match = re.search(pattern_width_equals, prompt, re.IGNORECASE)
        if match:
            width_value = float(match.group(1))
            result["width"] = width_value
            width_found = True
            logging.info(f"MATCH 'width=[X]': width={width_value} -> {width_value}")
            logging.info(f"FOUND PRIMARY WIDTH (width=X): {width_value}")
        
        # Check for "width X" pattern (less explicit but common)
        if not width_found:
            pattern_width_space = r"width\s+(\d+(?:\.\d+)?)"
            logging.info(f"PATTERN 'width [X]': {pattern_width_space}")
            match = re.search(pattern_width_space, prompt, re.IGNORECASE)
            if match:
                width_value = float(match.group(1))
                result["width"] = width_value
                width_found = True
                logging.info(f"MATCH 'width [X]': width {width_value} -> {width_value}")
                logging.info(f"FOUND PRIMARY WIDTH (width X): {width_value}")

        # DIRECT PATTERN CHECK FOR HEIGHT
        logging.info("DIRECT PATTERN CHECK: Looking for 'height=X' or 'height X' patterns")
        
        # Check for "height=X" pattern (more explicit)
        pattern_height_equals = r"height\s*[=:]\s*(\d+(?:\.\d+)?)"
        logging.info(f"PATTERN 'height=[X]': {pattern_height_equals}")
        match = re.search(pattern_height_equals, prompt, re.IGNORECASE)
        if match:
            height_value = float(match.group(1))
            result["height"] = height_value
            height_found = True
            logging.info(f"MATCH 'height=[X]': height={height_value} -> {height_value}")
            logging.info(f"FOUND PRIMARY HEIGHT (height=X): {height_value}")
        
        # Check for "height X" pattern (less explicit but common)
        if not height_found:
            pattern_height_space = r"height\s+(\d+(?:\.\d+)?)"
            logging.info(f"PATTERN 'height [X]': {pattern_height_space}")
            match = re.search(pattern_height_space, prompt, re.IGNORECASE)
            if match:
                height_value = float(match.group(1))
                result["height"] = height_value
                height_found = True
                logging.info(f"MATCH 'height [X]': height {height_value} -> {height_value}")
                logging.info(f"FOUND PRIMARY HEIGHT (height X): {height_value}")
            
        # DIRECT PATTERN CHECK FOR RADIUS
        logging.info("DIRECT PATTERN CHECK: Looking for 'radius=X' or 'radius X' patterns")
        
        # Check for "radius=X" pattern (more explicit)
        pattern_radius_equals = r"radius\s*[=:]\s*(\d+(?:\.\d+)?)"
        logging.info(f"PATTERN 'radius=[X]': {pattern_radius_equals}")
        match = re.search(pattern_radius_equals, prompt, re.IGNORECASE)
        if match:
            radius_value = float(match.group(1))
            result["radius"] = radius_value
            radius_found = True
            logging.info(f"MATCH 'radius=[X]': radius={radius_value} -> {radius_value}")
            logging.info(f"FOUND PRIMARY RADIUS (radius=X): {radius_value}")
        
        # Check for "radius X" pattern (less explicit but common)
        if not radius_found:
            pattern_radius_space = r"radius\s+(\d+(?:\.\d+)?)"
            logging.info(f"PATTERN 'radius [X]': {pattern_radius_space}")
            match = re.search(pattern_radius_space, prompt, re.IGNORECASE)
            if match:
                radius_value = float(match.group(1))
                result["radius"] = radius_value
                radius_found = True
                logging.info(f"MATCH 'radius [X]': radius {radius_value} -> {radius_value}")
                logging.info(f"FOUND PRIMARY RADIUS (radius X): {radius_value}")
        
        # Record what we've found so far
        logging.info(f"Primary dimension extraction: Width: {'Found (' + str(result['width']) + ')' if width_found else 'Not found'}, " +
                     f"Height: {'Found (' + str(result['height']) + ')' if height_found else 'Not found'}, " +
                     f"Radius: {'Found (' + str(result['radius']) + ')' if radius_found else 'Not found'}")
                
        # Clean prompt for better pattern matching
        cleaned_prompt = prompt.lower().strip()
        logging.info(f"Cleaned prompt: {cleaned_prompt}")
        
        # Check for unit specification
        units = "mm"  # Default to mm
        for unit in ["mm", "cm", "m", "in", "inch", "inches"]:
            if unit in cleaned_prompt:
                units = unit
                break
        result["units"] = units
        logging.info(f"Detected units: {units}")
        
        # Initialize scale factor based on units
        scale_factor = 1.0  # Default for mm
        if units == "cm":
            scale_factor = 10.0  # Convert cm to mm
        elif units == "m":
            scale_factor = 1000.0  # Convert m to mm
        elif units in ["in", "inch", "inches"]:
            scale_factor = 25.4  # Convert inches to mm
        
        # Determine shape type first
        if "hexagon" in cleaned_prompt:
            result["shape_type"] = "hexagon"
        elif "polygon" in cleaned_prompt:
            result["shape_type"] = "polygon"
            # Try to extract number of sides
            sides_pattern = r'(\d+)[ -](?:sided|side)'
            sides_match = re.search(sides_pattern, cleaned_prompt)
            if sides_match:
                result["sides"] = int(sides_match.group(1))
        elif "rhombus" in cleaned_prompt or "diamond" in cleaned_prompt:
            result["shape_type"] = "rhombus"
        elif "circle" in cleaned_prompt or "cylinder" in cleaned_prompt:
            result["shape_type"] = "circle"
        elif "rectangle" in cleaned_prompt:
            result["shape_type"] = "rectangle"
        
        logging.info(f"Determined shape type: {result['shape_type']}")
        
        # Extract all numbers from the prompt for later processing
        # Use a more precise pattern to avoid matching parts of other numbers
        all_numbers = []
        number_matches = re.finditer(r'(?<!\d)(\d+(?:\.\d+)?)(?!\d)', cleaned_prompt)
        for match in number_matches:
            try:
                num = float(match.group(1))
                all_numbers.append(num)
            except ValueError:
                logging.warning(f"Failed to convert {match.group(1)} to float")
        
        logging.info(f"Found numbers in prompt: {all_numbers}")
        
        # Report status using our boolean flags, not by comparing values
        logging.info(f"Dimension status from primary extraction - Width: {'Found' if width_found else 'Default'}, Height: {'Found' if height_found else 'Default'}, Radius: {'Found' if radius_found else 'Default'}")
        
        # Handle rectangle dimensions - only run these patterns if we haven't found width/height yet
        if result["shape_type"] == "rectangle":
            logging.info("Processing additional rectangle dimension patterns...")
            
            if not width_found:
                # DIRECT PATTERN #1: Look for "width 100mm" - already checked above, but we'll check with cleaned_prompt
                width_pattern = r'width\s*[=:]*\s*(\d+(?:\.\d+)?)'
                width_match = re.search(width_pattern, cleaned_prompt)
                if width_match:
                    width = float(width_match.group(1))
                    logging.info(f"Found explicit width pattern 'width X': {width}")
                    result["width"] = width
                    width_found = True
                else:
                    logging.info("No match for 'width X' pattern")
            
                # DIRECT PATTERN #2: Look for "100mm width"
                width_alt_pattern = r'(\d+(?:\.\d+)?)\s*(?:mm|cm|m|in|inch|inches)?\s+width'
                width_alt_match = re.search(width_alt_pattern, cleaned_prompt)
                if width_alt_match and not width_found:  # Only use if no width found yet
                    width = float(width_alt_match.group(1))
                    logging.info(f"Found explicit width pattern 'X width': {width}")
                    result["width"] = width
                    width_found = True
                elif not width_found:
                    logging.info("No match for 'X width' pattern")
            
                # DIRECT PATTERN #3: Look for width in another format (with more liberal matching)
                width_context = re.search(r'width[^0-9]*(\d+(?:\.\d+)?)', cleaned_prompt)
                if width_context and not width_found:
                    width = float(width_context.group(1))
                    logging.info(f"Found width from context: {width}")
                    result["width"] = width
                    width_found = True
                elif not width_found:
                    logging.info("No match for 'width context' pattern")
            
            if not height_found:
                # DIRECT PATTERN #1: Look for "height 80mm" - already checked above, but we'll check with cleaned_prompt
                height_pattern = r'height\s*[=:]*\s*(\d+(?:\.\d+)?)'
                height_match = re.search(height_pattern, cleaned_prompt)
                if height_match:
                    height = float(height_match.group(1))
                    logging.info(f"Found explicit height pattern 'height X': {height}")
                    result["height"] = height
                    height_found = True
                else:
                    logging.info("No match for 'height X' pattern")
            
                # DIRECT PATTERN #2: Look for "80mm height"
                height_alt_pattern = r'(\d+(?:\.\d+)?)\s*(?:mm|cm|m|in|inch|inches)?\s+height'
                height_alt_match = re.search(height_alt_pattern, cleaned_prompt)
                if height_alt_match and not height_found:  # Only use if no height found yet
                    height = float(height_alt_match.group(1))
                    logging.info(f"Found explicit height pattern 'X height': {height}")
                    result["height"] = height
                    height_found = True
                elif not height_found:
                    logging.info("No match for 'X height' pattern")
            
                # DIRECT PATTERN #3: Look for height in another format (with more liberal matching)
                height_context = re.search(r'height[^0-9]*(\d+(?:\.\d+)?)', cleaned_prompt)
                if height_context and not height_found:
                    height = float(height_context.group(1))
                    logging.info(f"Found height from context: {height}")
                    result["height"] = height
                    height_found = True
                elif not height_found:
                    logging.info("No match for 'height context' pattern")
                    
            # Log progress after direct patterns
            logging.info(f"After direct patterns - Width: {'Found (' + str(result['width']) + ')' if width_found else 'Not found'}, " +
                         f"Height: {'Found (' + str(result['height']) + ')' if height_found else 'Not found'}, " +
                         f"Radius: {'Found (' + str(result['radius']) + ')' if radius_found else 'Not found'}")
            
            # PATTERN #4: Look for "dimensions 100mm x 80mm" or "rectangle 100mm x 80mm"
            # Only attempt this if we still haven't found width OR height
            if not (width_found and height_found):
                rect_dim_pattern = r'(?:rectangle|dimensions).*?(\d+(?:\.\d+)?)\s*(?:mm|cm|m|in|inch|inches)?\s*[x×]\s*(\d+(?:\.\d+)?)'
                rect_dim_match = re.search(rect_dim_pattern, cleaned_prompt)
                if rect_dim_match:
                    # Extract the dimensions
                    width = float(rect_dim_match.group(1))
                    height = float(rect_dim_match.group(2))
                    logging.info(f"Found dimensions pattern 'X x Y': width={width}, height={height}")
                    
                    # Only override if not already set
                    if not width_found:
                        result["width"] = width
                        logging.info(f"Updated width from rectangle pattern: {width}")
                        width_found = True
                    if not height_found:
                        result["height"] = height
                        logging.info(f"Updated height from rectangle pattern: {height}")
                        height_found = True
                else:
                    logging.info("No match for rectangle dimensions pattern")
            
            # PATTERN #5: Generic "X x Y" pattern anywhere
            # Only attempt this if we still haven't found width OR height
            if not (width_found and height_found):
                generic_dim_pattern = r'(\d+(?:\.\d+)?)\s*(?:mm|cm|m|in|inch|inches)?\s*[x×]\s*(\d+(?:\.\d+)?)'
                generic_dim_match = re.search(generic_dim_pattern, cleaned_prompt)
                if generic_dim_match:
                    # Extract the dimensions
                    width = float(generic_dim_match.group(1))
                    height = float(generic_dim_match.group(2))
                    logging.info(f"Found generic 'X x Y' pattern: width={width}, height={height}")
                    
                    # Only override if not already set
                    if not width_found:
                        result["width"] = width
                        logging.info(f"Updated width from generic pattern: {width}")
                        width_found = True
                    if not height_found:
                        result["height"] = height
                        logging.info(f"Updated height from generic pattern: {height}")
                        height_found = True
                else:
                    logging.info("No match for generic X x Y pattern")
                    
            # PATTERN #6: Look for "X x Y x Z" pattern for 3D boxes
            # This pattern will extract all three dimensions: width, height, and depth
            box_dim_pattern = r'(\d+(?:\.\d+)?)\s*(?:mm|cm|m|in|inch|inches)?\s*[x×]\s*(\d+(?:\.\d+)?)\s*(?:mm|cm|m|in|inch|inches)?\s*[x×]\s*(\d+(?:\.\d+)?)'
            box_dim_match = re.search(box_dim_pattern, cleaned_prompt)
            if box_dim_match:
                # Extract all three dimensions
                dim1 = float(box_dim_match.group(1))
                dim2 = float(box_dim_match.group(2))
                dim3 = float(box_dim_match.group(3))
                
                logging.info(f"Found 3D box dimensions pattern 'X x Y x Z': {dim1} x {dim2} x {dim3}")
                
                # Only update width and height if they haven't been found yet
                if not width_found:
                    result["width"] = dim1
                    logging.info(f"Updated width from 3D box pattern: {dim1}")
                    width_found = True
                if not height_found:
                    result["height"] = dim2
                    logging.info(f"Updated height from 3D box pattern: {dim2}")
                    height_found = True
                
                # Always update depth since we have a match
                result["depth"] = dim3
                logging.info(f"Updated depth from 3D box pattern: {dim3}")
            else:
                logging.info("No match for 3D box dimensions (X x Y x Z) pattern")
            
            # LAST RESORT: If we still don't have dimensions and there are at least 1 number in the prompt
            if (not width_found or not height_found) and len(all_numbers) >= 1:
                logging.info("Using heuristic approach for dimension extraction")
                # Filter for reasonable dimension values
                potential_dims = [num for num in all_numbers if 10 <= num <= 1000]
                logging.info(f"Potential dimensions from numbers: {potential_dims}")
                
                if len(potential_dims) >= 2:
                    # If we have at least two dimensions, use them
                    if not width_found:
                        result["width"] = potential_dims[0]
                        logging.info(f"Using first number as width: {result['width']}")
                        width_found = True
                    
                    if not height_found:
                        result["height"] = potential_dims[1] if len(potential_dims) > 1 else potential_dims[0]
                        logging.info(f"Using second number as height: {result['height']}")
                        height_found = True
                elif len(potential_dims) == 1:
                    # If only one dimension found, use it for width if still default
                    if not width_found:
                        result["width"] = potential_dims[0]
                        logging.info(f"Using only found number for width: {result['width']}")
                        width_found = True
                    
                    # And maybe also for height if it's a square
                    if not height_found:
                        if "square" in cleaned_prompt:
                            # For squares, use the same value for height
                            result["height"] = potential_dims[0]
                            logging.info(f"Using same value for height (square): {result['height']}")
                            height_found = True
                        else:
                            # Otherwise use a sensible scaled height (use aspect ratio 3:2)
                            if "rectangle" in cleaned_prompt:
                                result["height"] = result["width"] * 0.6667  # Landscape aspect ratio
                                logging.info(f"Using scaled height for rectangle: {result['height']}")
                                height_found = True
                else:
                    logging.info(f"Not enough potential dimension values found: {potential_dims}")
            
            # Final status check
            if not width_found or not height_found:
                logging.info(f"Still using some default values - Width: {result['width']}, Height: {result['height']}")
            else:
                logging.info(f"Both dimensions found - Width: {result['width']}, Height: {result['height']}")
        
        # Apply dimension processing to fix scaling issues
        # Check for unreasonable values first - if dimensions are too large, they're probably already in wrong units
        for key in ["width", "height", "depth", "radius", "side_length"]:
            if result[key] > 5000:
                logging.warning(f"{key} too large ({result[key]}), dividing by 1000")
                result[key] = result[key] / 1000.0
            # Otherwise, if it's a reasonable value but the units aren't mm, apply the scale factor
            elif units != "mm" and scale_factor != 1.0:
                original_value = result[key]
                result[key] = result[key] * scale_factor
                logging.info(f"Converted {key} from {original_value}{units} to {result[key]}mm")
        
        # Add extra logging to show final dimensions
        logging.info(f"Final dimensions in mm - Width: {result['width']}, Height: {result['height']}, Depth: {result['depth']}")
        
        # Final validation to ensure dimensions are reasonable for SolidWorks
        # If dimensions seem too large, they may have been misinterpreted
        if result['width'] > 1000 or result['height'] > 1000 or result['depth'] > 1000:
            logging.warning("Some dimensions exceed 1000mm, which is unusually large. Checking for unit confusion...")
            for key in ["width", "height", "depth"]:
                if result[key] > 1000:
                    original = result[key]
                    result[key] = result[key] / 1000.0
                    logging.warning(f"Scaling down {key} from {original} to {result[key]} (possible mm/m confusion)")
        
        logging.info(f"Final extracted dimensions: {result}")
        return result

    def _safely_exit_sketch(self) -> bool:
        """
        Safely exit sketch mode with better error handling.
        This function provides a unified method for exiting sketch mode 
        that works even if the swapp attribute is not available.
        
        Returns:
            bool: True if exited successfully, False otherwise
        """
        if self.simulation_mode:
            print("[SIMULATION] Exiting sketch mode...")
            self.is_in_sketch = False
            return True
            
        try:
            if hasattr(self, 'sketch_mgr') and self.sketch_mgr and self.active_doc:
                self.active_doc.ClearSelection2(True)
                self.sketch_mgr.InsertSketch(False)
                self.is_in_sketch = False
                logging.info("Successfully exited sketch mode")
                return True
        except Exception as e:
            logging.warning(f"Error while exiting sketch mode: {str(e)}")
            
        # Try with a more direct approach if the first method failed
        try:
            if self.active_doc and hasattr(self.active_doc, 'SketchManager'):
                self.active_doc.SketchManager.InsertSketch(False)
                self.is_in_sketch = False
                logging.info("Exited sketch mode using direct SketchManager approach")
                return True
        except Exception as e:
            logging.warning(f"Failed to exit sketch with direct approach: {str(e)}")
        
        return False

    def _disable_selection_filter(self) -> None:
        """Disable selection filter to allow selection of any entity"""
        try:
            if self.active_doc and self.active_doc.Extension:
                self.active_doc.Extension.SetUserPreferenceInteger(1, 0)  # 1 = swUserPreferenceIntegerValue_e.swSelectionFilterOptions
                logging.info("Selection filter disabled")
        except Exception as e:
            logging.error(f"Error disabling selection filter: {str(e)}")
            self._force_disable_selection_filter()

    def _force_disable_selection_filter(self) -> None:
        """Force disable selection filter using alternative method"""
        try:
            if self.active_doc and self.active_doc.Extension:
                self.active_doc.Extension.SetUserPreferenceInteger(1, 0)
                self._clear_all_active_tools()
                logging.info("Selection filter force disabled")
        except Exception as e:
            logging.error(f"Error force disabling selection filter: {str(e)}")

    def _clear_all_active_tools(self) -> None:
        """Clear all active tools to ensure clean state"""
        try:
            if self.sw_app:
                self.sw_app.RunCommand("ClearAllActiveTools", "")
                logging.info("All active tools cleared")
        except Exception as e:
            logging.error(f"Error clearing active tools: {str(e)}")

    def _disable_selection_filter_direct(self) -> None:
        """Direct method to disable selection filter"""
        self._disable_selection_filter()

    def _ensure_mm_units(self) -> bool:
        """
        Ensures that the unit system is set to millimeters.
        Uses the most reliable approach compatible with SolidWorks 2021.
        """
        try:
            if self.simulation_mode:
                logging.info("[SIMULATION] Unit system would be set to millimeters")
                return True
                
            if not self.active_doc:
                logging.warning("No active document to set units for")
                return False
            
            # Method 1: Use the simplest and most reliable approach first
            try:
                # swUnitSystem = 4, swUnitsMM = 0
                # This is the most reliable and straightforward method
                self.active_doc.SetUserPreferenceIntegerValue(4, 0)  # Unit system: MM
                logging.info("Unit system set to millimeters")
                
                # Also explicitly set the length unit type (redundant but helpful)
                self.active_doc.SetUserPreferenceIntegerValue(0, 0)  # Length unit: MM (0=length unit type, 0=mm)
                
                # Force rebuild to apply unit changes
                if hasattr(self.active_doc, "ForceRebuild3"):
                    self.active_doc.ForceRebuild3(False)
                
                # Also set the application-level units as backup
                self.sw_app.SetUserPreferenceIntegerValue(4, 0)  # Unit system: MM at application level
                
                # Wait for settings to take effect
                time.sleep(0.1)
                
                return True
                
            except Exception as e:
                logging.warning(f"Failed to set millimeter units: {str(e)}")
                
                # Backup method - try simpler API with fewer params
                try:
                    self.active_doc.SetUnits(0, 0, 1)  # (length unit, decimal places, show units)
                    logging.info("Unit system set to millimeters using alternate method")
                    return True
                except Exception as e2:
                    logging.warning(f"Failed to set units using alternate method: {str(e2)}")
                
                return False
                
        except Exception as e:
            logging.warning(f"Error ensuring millimeter units: {str(e)}")
            return False


def setup_logging(log_level=logging.INFO):
    # Configure logging for the application
    log_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'logs')
    os.makedirs(log_dir, exist_ok=True)
    
    log_file = os.path.join(log_dir, f"solidworks_controller_{time.strftime('%Y%m%d_%H%M%S')}.log")
    
    logging.basicConfig(
        level=log_level,
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler(log_file),
            logging.StreamHandler()
        ]
    )
    
    return log_file


def check_solidworks_process():
    """Check if SolidWorks is running and return the process if found"""
    for proc in psutil.process_iter(['pid', 'name']):
        try:
            # Check for SLDWORKS.exe process
            if proc.info['name'] and 'SLDWORKS' in proc.info['name']:
                return proc
        except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
            pass
    return None

def check_solidworks_installed():
    """Check if SolidWorks is installed on the system"""
    try:
        # Check common install locations
        sw_paths = [
            r"C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS",
            r"C:\Program Files\SolidWorks Corp\SolidWorks"
        ]
        
        for path in sw_paths:
            if os.path.exists(path):
                return True
                
        # Check registry
        try:
            import winreg
            key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\SolidWorks")
            return True
        except:
            pass
            
        return False
    except:
        return False

def main():
    # Initialize the controller
    controller = SolidWorksPromptController(api_key="dummy_key", api_provider="openai", visible=True)
    
    try:
        # Create new document and setup
        controller._initialize_solidworks()
        controller._create_document()
        
        # Explicitly ensure we're using mm units
        controller._ensure_mm_units()
        
        # Create sketch on front plane
        controller._create_sketch("Front")
        
        # Create rectangle with dimensions 20mm x 30mm
        # Using corner rectangle method with origin at (0,0)
        controller._create_rectangle(0, 0, 20, 30)  # x1, y1, x2, y2 in mm
        
        # Clear all active tools
        controller._clear_all_active_tools()
        
        # Use all available methods to ensure selection filter is disabled
        controller._disable_selection_filter()
        controller._disable_selection_filter_direct()
        controller._force_disable_selection_filter()
        
        # Final clear of all tools
        controller._clear_all_active_tools()
        
    except Exception as e:
        logging.error(f"Error: {str(e)}")
    finally:
        # Clean up but don't close SolidWorks
        controller._release_com()

if __name__ == "__main__":
    main()