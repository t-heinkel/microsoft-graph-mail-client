from configparser import SectionProxy
from azure.identity import DeviceCodeCredential
from msgraph import GraphServiceClient
from msgraph.generated.users.item.user_item_request_builder import UserItemRequestBuilder
from msgraph.generated.users.item.mail_folders.item.messages.messages_request_builder import (
    MessagesRequestBuilder)
from msgraph.generated.users.item.send_mail.send_mail_post_request_body import (
    SendMailPostRequestBody)
from msgraph.generated.models.message import Message
from msgraph.generated.models.item_body import ItemBody
from msgraph.generated.models.body_type import BodyType
from msgraph.generated.models.recipient import Recipient
from msgraph.generated.models.email_address import EmailAddress
import webbrowser

class Graph:
    settings: SectionProxy
    device_code_credential: DeviceCodeCredential
    user_client: GraphServiceClient

    def __init__(self, config: SectionProxy):
        self.settings = config
        client_id = self.settings['clientId']
        tenant_id = self.settings['tenantId']
        graph_scopes = self.settings['graphUserScopes'].split(' ')
        
        # Store callback reference
        self.device_code_callback = None
        
        # Custom prompt function for GUI
        def device_code_prompt(verification_uri, user_code, expires_in):
            if self.device_code_callback:
                # Use the GUI callback if provided
                self.device_code_callback(verification_uri, user_code, expires_in)
            else:
                # Fallback to console output
                print(f"To complete authentication, go to: {verification_uri}")
                print(f"Enter the code: {user_code}")
                print(f"Code expires in {expires_in} seconds")
                
                # Automatically open the browser
                try:
                    webbrowser.open(verification_uri)
                    print("Browser opened automatically. Please complete the authentication.")
                except:
                    print("Could not open browser automatically. Please open the URL manually.")
        
        self.device_code_credential = DeviceCodeCredential(
            client_id, 
            tenant_id=tenant_id,
            prompt_callback=device_code_prompt
        )
        self.user_client = GraphServiceClient(self.device_code_credential, graph_scopes)
    
    def set_device_code_callback(self, callback):
        """Set the device code callback function after initialization"""
        self.device_code_callback = callback

    async def get_user_token(self):
        graph_scopes = self.settings['graphUserScopes']
        access_token = self.device_code_credential.get_token(graph_scopes)
        return access_token.token

    async def get_user(self):
        # Only request specific properties using $select
        query_params = UserItemRequestBuilder.UserItemRequestBuilderGetQueryParameters(
            select=['displayName', 'mail', 'userPrincipalName']
        )
        request_config = UserItemRequestBuilder.UserItemRequestBuilderGetRequestConfiguration(
            query_parameters=query_params
        )
        user = await self.user_client.me.get(request_configuration=request_config)
        return user

    async def get_inbox(self):
        query_params = MessagesRequestBuilder.MessagesRequestBuilderGetQueryParameters(
            # Only request specific properties
            select=['from', 'isRead', 'receivedDateTime', 'subject'],
            # Get at most 25 results
            top=25,
            # Sort by received time, newest first
            orderby=['receivedDateTime DESC']
        )
        request_config = MessagesRequestBuilder.MessagesRequestBuilderGetRequestConfiguration(
            query_parameters=query_params
        )
        messages = await self.user_client.me.mail_folders.by_mail_folder_id('inbox').messages.get(
            request_configuration=request_config)
        return messages

    async def send_mail(self, subject: str, body: str, recipient: str, is_html: bool = True):
        """
        Send an email via Microsoft Graph
        
        Args:
            subject: Email subject line
            body: Email content (can be HTML or plain text)
            recipient: Recipient email address
            is_html: If True, sends as HTML email. If False, sends as plain text.
        """
        message = Message()
        message.subject = subject
        message.body = ItemBody()
        
        # Set content type based on whether HTML is enabled
        if is_html:
            message.body.content_type = BodyType.Html
        else:
            message.body.content_type = BodyType.Text
            
        message.body.content = body

        to_recipient = Recipient()
        to_recipient.email_address = EmailAddress()
        to_recipient.email_address.address = recipient
        message.to_recipients = []
        message.to_recipients.append(to_recipient)

        request_body = SendMailPostRequestBody()
        request_body.message = message

        await self.user_client.me.send_mail.post(body=request_body)