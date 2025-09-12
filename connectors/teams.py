import os
import sys

# Add shared_utils to Python path
import sys
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

import io
import base64
from datetime import datetime
import requests
import traceback
import time
from queue import Queue
from functools import wraps
from urllib.parse import urlparse, quote

import jwt

from typing import Dict, Optional, List, BinaryIO, Union, Literal
from pydantic import Field

# Authentication imports
import msal
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.hazmat.primitives import serialization, hashes
from cryptography.hazmat.backends import default_backend

# Shared utility imports
from shared_utils.standard_document_model import StandardizedDocument
from shared_utils.logging_config import configure_logger
from shared_utils.connector_models import BaseConnector,retry_on_error

logger = configure_logger(__name__)

# TeamIntegration Class 
class TeamIntegration:
    def __init__(self,  tenant_id: str, client_id: str, certificate_base64: str, certificate_password: str):

        # Connector Type
        self.connector_type = "Teams"
        self.name = f"Teams Connector"

        # Microsoft URL
        self.microsoft_graph_url = "https://graph.microsoft.com/v1.0" 

        # Mode for Testing
        self.test_mode = True

        # Authentication parameters
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.certificate_base64 = certificate_base64
        self.certificate_password = certificate_password

        # Access Token
        self.access_token = None

        # Validate all Constructor Attributes
        if not all([self.tenant_id,self.client_id,self.certificate_base64,self.certificate_password]):
            missing_vars = []
            if not self.tenant_id: missing_vars.append(self.tenant_id)
            if not self.client_id: missing_vars.append(self.client_id)
            if not self.certificate_base64 : missing_vars.append(self.certificate_base64)
            if not self.certificate_password : missing_vars.append(self.certificate_password)
            raise ValueError(f"Missing required parameters for OutlookIntegration: {', '.join(missing_vars)}")


    # Get Access Token
    def _get_access_token(self):
        """Obtains an access token using certificate-based authentication."""
        try:

            if self.test_mode:
                logger.info("Test mode enabled - returning dummy access token")
                return """EwBYBMl6BAAUBKgm8k1UswUNwklmy2v7U/S+1fEAAY6sv+HxtCOog+oIkU/F/Bga+c5nziDeoQqV2siIpXeCOHdUDfKjJ3DWFIx6lWb0L9LZfDHuBHPF1kTovQFlJsbcoJvwMaO73lM+nyejaIvi/AoSkQROHoJqpfOXgxz+DvoEAcOfpwXFf8eqKpqkf9WGJ6OLkePmNToWTGnet5UOdtAQzRrx81/ohh6+NLopac34huZdVzwDnj/RMLb/4YyKrj2GpocfKr0GQ/fRwgwRHkLB3L6fn1tR5pf5+6u9V8XYlVzgQNs6ocqNKX4ubARVkAQkoGbu4KP0kq4laa+/vYCAcasTfvX1bkwMnTv+4kBaPE69YWQcUahPhwqKjJgQZgAAEAV9G4++5MWyark09xTyNmUgAxP/JVdzFB2uwMHuE3DvKGRmQBpv70v7jjP06SNwQc6jk3qL0otPcvGOhPcIjMJQNnnS3NyNiXMZbVvIA+GyMn2y8EZ9IgCYrvWcVZeoM8N1jEh38/hqaLbOs0/lgX8I9rPuvJvGkOYbIdcTeta8Kz2AqUKHEEqmY/qgPzmcAdCfv9YI/XadcU3ZWE8mc0OOuStsQVvHwR9B52g5JatiW6CnYTZBnjSDGtuEOVRGg1bR40dYEVHRC5nMofvJczy0rTrxpbJJ79aB93DnQqpEqH1ofSuFcGwXEK9038wLlhFFZ1ej8n67KLEr0L0cPLcjf63aHABdBrjR2IS40tPOJgxNNBmv1ICqeypIgGCsojbSKPaliaB4dsGNiUlnbJctAzi11ifNMF+gw62E2suI9eHfVjmfxY+saBrDS5c7imOHnzx7TrfnDlmu0XBw51PIxMtwMpCu3A3bYgHh+GYLYmWO3t8DE84LkKgf1uSpnXGvJUuXmczBxO0mLKvZ5CQK7qdz/YxA2d38uSdeGguWQICB68O43JkNP+wIh/XR/FfU80EvolVhewbJoqM7dc4NnVu0kgUJzxo9mXY5asK5Zq961fsGclHTG2lZMZ5cKA2sx35vobEhbpbovMPebrHtb11PAnnGtwPim7OwzK1Vbuuna9w1t6JSpbCM30fWUdlUX9z02qv3jupY//sHsdL4BJmJN0KAf9YaQ72JU/a3OasXrM8SzyNX1++sWoZrK2EkdxnTbK0TtVZTmcWWjBLvtllyTTZCt+t+mrELPkvScgk+3OTh5xVpfC+yXPU+oBNtmlkGhTKQ+W2KJOsXR7vHE7EmgBvl3ndLK3Pn5XAUzdy6TRxtsEqmApLsUH+7K5ueOgGqnDYCX1vwcLfxhmUQOfJNZhMB3aUuUwaRD3GOzfJTG0iClDAWavC4B/BRTcoHqzXr+D85UT3rDYwU1cNztxwpnjHBNjzwt3MO+WrYEGR1KXv1FJJ6/HNGZfyStepf7gz3NsbFYtoxnmOps0WpJ+33WUwFCxgaO0adlKv9EgrRUpTi6T/mX1LVSc9Zn64ZXQM="""

            # Decode the base64 PFX data
            try:
                # Decode base64 text to binary
                pfx_data = base64.b64decode(self.certificate_base64)
                logger.info("Successfully decoded PFX certificate from base64")
            except Exception as decode_error:
                logger.error(f"Error decoding PFX certificate from base64: {str(decode_error)}")
                raise ValueError("Invalid base64-encoded PFX certificate") from decode_error
            
            # Load certificate and private key from decoded PFX data
            try:
                private_key, certificate, _ = pkcs12.load_key_and_certificates(
                    pfx_data,
                    self.certificate_password.encode() if self.certificate_password else None,
                    default_backend()
                )
                logger.info("Successfully loaded certificate and private key from PFX data")
            except Exception as cert_error:
                logger.error(f"Error loading certificate from PFX data: {str(cert_error)}")
                raise ValueError("Invalid PFX certificate or password") from cert_error
            
            # Get certificate thumbprint and private key in PEM format
            thumbprint = certificate.fingerprint(hashes.SHA1()).hex()
            private_key_pem = private_key.private_bytes(
                encoding=serialization.Encoding.PEM,
                format=serialization.PrivateFormat.PKCS8,
                encryption_algorithm=serialization.NoEncryption()
            ).decode("utf-8")
            
            # Initialize MSAL client
            authority = f"https://login.microsoftonline.com/{self.tenant_id}"
            app = msal.ConfidentialClientApplication(
                self.client_id,
                authority=authority,
                client_credential={
                    "private_key": private_key_pem,
                    "thumbprint": thumbprint,
                }
            )
            
            # Get token
            scope = ["https://graph.microsoft.com/.default"]
            result = app.acquire_token_for_client(scopes=scope)
            
            if "access_token" not in result:
                raise Exception(f"Failed to acquire token: {result.get('error_description')}")
            
            return result["access_token"]
            
        except Exception as e:
            logger.error(f"Error getting access token: {str(e)}", exc_info=True)
            raise RuntimeError("Failed to obtain access token") from e


    # Method : Make Request with Retry Logic
    @retry_on_error(max_retries=3, initial_delay=1)
    def _make_request(self, url: str, method: str = "GET") -> requests.Response:
        """Makes an authenticated request to Outlook REST API."""
        headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Accept": "application/json",
            "Content-Type": "application/json;odata=verbose"
        }

        response = requests.request(method, url, headers=headers)
        response.raise_for_status()
        return response 
    
    # Method : Test Connection Method to Check wheteher connection is done or not
    def test_connection(self):
        """
        Connect Method to check connection 
        """
        try:
            url = f"{self.microsoft_graph_url}/me"
            response = self._make_request(url)
            return response.json()
        except Exception as e:
            logger.error(f"Error : {e}") 
            return False
        
    # Method : Microsoft Teams Groups
    def support_group(self):
        return True
    
    # Method : Connect 
    def connect(self) -> bool:
        """Connect to Teams - already done in __init__"""
        return self.access_token is not None
    
    # Method : Downlaod all attachments content
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Synchronous wrapper for download_file"""
        try:
            if file_path is None:
                logger.warning("File path is None, cannot download file.")
                return b""

            response = self._make_request(file_path)
            response.raise_for_status()
            return response.content # raw file byte
        
        except Exception as e:
            logger.error(f"Failed to download attachment for message {file_path}: {str(e)}", exc_info=True)
            return None
    
    # Get all Teams Groups
    def get_all_team_groups(self):
        try:    
            url  = f"{self.microsoft_graph_url}/groups?$filter = "
            all_teams = self._make_request(url)
        except Exception as e:
            logger.error(f"Error : {e}")

    
    