import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import asyncio
import threading
import configparser
import webbrowser
from msgraph.generated.models.o_data_errors.o_data_error import ODataError
from graph import Graph
import pandas as pd
import re
import html

class EmailGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Microsoft Graph Email Sender")
        self.root.geometry("700x800")
        
        # Initialize variables
        self.graph = None
        self.user_authenticated = False
        self.input_file = ""
        self.message_content = ""
        self.subject = ""
        self.device_code = ""
        self.verification_uri = ""
        self.html_enabled = tk.BooleanVar(value=True)  # HTML enabled by default
        
        self.setup_ui()
        self.setup_graph()
    
    def setup_ui(self):
        # Create notebook for tabs
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Authentication Tab
        auth_frame = ttk.Frame(notebook)
        notebook.add(auth_frame, text="Authentication")
        self.setup_auth_tab(auth_frame)
        
        # Configuration Tab
        config_frame = ttk.Frame(notebook)
        notebook.add(config_frame, text="Configuration")
        self.setup_config_tab(config_frame)
        
        # Send Email Tab
        send_frame = ttk.Frame(notebook)
        notebook.add(send_frame, text="Send Emails")
        self.setup_send_tab(send_frame)
    
    def setup_auth_tab(self, frame):
        # Authentication status
        ttk.Label(frame, text="Microsoft Graph Authentication", font=('Arial', 14, 'bold')).pack(pady=10)
        
        self.auth_status_label = ttk.Label(frame, text="Not authenticated", foreground="red")
        self.auth_status_label.pack(pady=5)
        
        # Authentication instructions
        instructions = ttk.Label(frame, text="Click 'Authenticate' to sign in to Microsoft Graph.\n"
                                           "A browser window will open for you to complete authentication.",
                                justify='center')
        instructions.pack(pady=10)
        
        # Authentication button
        self.auth_button = ttk.Button(frame, text="Authenticate", command=self.authenticate)
        self.auth_button.pack(pady=10)
        
        # User info display
        self.user_info_text = scrolledtext.ScrolledText(frame, height=5, width=60, state='disabled')
        self.user_info_text.pack(pady=10, fill='x')
        
        # Device code frame (initially hidden)
        self.device_code_frame = ttk.LabelFrame(frame, text="Authentication Code", padding="10")
        # Don't pack it initially - it will be packed when device code is displayed
        
        # Device code display
        self.device_code_text = scrolledtext.ScrolledText(self.device_code_frame, height=8, width=60, state='disabled')
        self.device_code_text.pack(pady=5, fill='both', expand=True)
        
        # Device code buttons
        button_frame = ttk.Frame(self.device_code_frame)
        button_frame.pack(pady=10)
        
        self.copy_code_button = ttk.Button(button_frame, text="Copy Code", command=self.copy_device_code, state='disabled')
        self.copy_code_button.pack(side='left', padx=5)
        
        self.open_browser_button = ttk.Button(button_frame, text="Open Login Page", command=self.open_login_url, state='disabled')
        self.open_browser_button.pack(side='left', padx=5)
    
    def setup_config_tab(self, frame):
        # HTML/Plain text toggle
        format_frame = ttk.LabelFrame(frame, text="Email Format", padding="10")
        format_frame.pack(fill='x', pady=(10, 20))
        
        ttk.Radiobutton(format_frame, text="HTML (supports bold, colors, emojis)", 
                       variable=self.html_enabled, value=True, command=self.update_message_instructions).pack(anchor='w')
        ttk.Radiobutton(format_frame, text="Plain Text (simple text only)", 
                       variable=self.html_enabled, value=False, command=self.update_message_instructions).pack(anchor='w')
        
        # Input file selection
        ttk.Label(frame, text="Excel Input File:", font=('Arial', 12, 'bold')).pack(anchor='w', pady=(10, 5))
        
        file_frame = ttk.Frame(frame)
        file_frame.pack(fill='x', pady=5)
        
        self.file_entry = ttk.Entry(file_frame, width=50)
        self.file_entry.pack(side='left', fill='x', expand=True)
        
        ttk.Button(file_frame, text="Browse", command=self.browse_input_file).pack(side='right', padx=(5, 0))
        
        # Subject input
        ttk.Label(frame, text="Email Subject:", font=('Arial', 12, 'bold')).pack(anchor='w', pady=(20, 5))
        self.subject_entry = ttk.Entry(frame, width=60)
        self.subject_entry.pack(fill='x', pady=5)
        
        # Message content
        ttk.Label(frame, text="Email Message:", font=('Arial', 12, 'bold')).pack(anchor='w', pady=(20, 5))
        
        message_frame = ttk.Frame(frame)
        message_frame.pack(fill='both', expand=True, pady=5)
        
        self.message_text = scrolledtext.ScrolledText(message_frame, height=15, width=60)
        self.message_text.pack(fill='both', expand=True)
        
        # Load message from file button
        ttk.Button(frame, text="Load Message from File", command=self.load_message_file).pack(pady=10)
        
        # HTML Formatting Help
        self.html_help_frame = ttk.LabelFrame(frame, text="HTML Formatting Examples", padding="10")
        self.html_help_frame.pack(fill='x', pady=10)
        
        html_examples = """Common HTML tags you can use:
• <b>Bold text</b> or <strong>Bold text</strong>
• <i>Italic text</i> or <em>Italic text</em>
• <u>Underlined text</u>
• <br> for line breaks
• <p>Paragraph</p>
• <h1>Large heading</h1>, <h2>Medium heading</h2>, <h3>Small heading</h3>
• <font color="red">Red text</font> or <font color="#FF0000">Red text</font>
• <font size="5">Large text</font>
• Emojis work directly: 😊 🎉 ✨ 📧 💼
• <ul><li>Bullet point 1</li><li>Bullet point 2</li></ul>
• <a href="https://example.com">Link text</a>"""
        
        self.html_help_text = tk.Text(self.html_help_frame, height=8, width=80, wrap=tk.WORD, 
                                     font=('Courier', 9), state='normal')
        self.html_help_text.insert(1.0, html_examples)
        self.html_help_text.config(state='disabled')
        self.html_help_text.pack(fill='both', expand=True)
        
        # Instructions (will be updated based on format selection)
        self.instructions_label = ttk.Label(frame, text="", justify='center', foreground='blue')
        self.instructions_label.pack(pady=10)
        
        # Now we can safely call these functions since html_help_frame exists
        self.update_message_instructions()
    
    def update_message_instructions(self):
        if self.html_enabled.get():
            instruction_text = """Use {column_name} to insert values from Excel columns.
HTML formatting is enabled - you can use bold, colors, emojis, etc.
Line breaks are automatically converted to <br> tags.
Example: <b>Hello {name}</b>, your order <font color="blue">{order_id}</font> is ready! 🎉"""
        else:
            instruction_text = """Use {column_name} to insert values from Excel columns.
Plain text mode - no HTML formatting available.
Example: Hello {name}, your order {order_id} is ready!"""
        
        self.instructions_label.config(text=instruction_text)
        self.update_html_help_visibility()
    
    def update_html_help_visibility(self):
        if self.html_enabled.get():
            self.html_help_frame.pack(fill='x', pady=10)
        else:
            self.html_help_frame.pack_forget()
    
    def setup_send_tab(self, frame):
        # Preview section
        ttk.Label(frame, text="Email Preview:", font=('Arial', 12, 'bold')).pack(anchor='w', pady=(10, 5))
        
        self.preview_text = scrolledtext.ScrolledText(frame, height=10, width=60, state='disabled')
        self.preview_text.pack(fill='both', expand=True, pady=5)
        
        # Buttons
        button_frame = ttk.Frame(frame)
        button_frame.pack(pady=20)
        
        ttk.Button(button_frame, text="Preview Emails", command=self.preview_emails).pack(side='left', padx=5)
        self.send_button = ttk.Button(button_frame, text="Send All Emails", command=self.send_emails, state='disabled')
        self.send_button.pack(side='left', padx=5)
        
        # Progress bar
        self.progress_var = tk.StringVar()
        self.progress_var.set("Ready")
        ttk.Label(frame, textvariable=self.progress_var).pack(pady=(20, 5))
        
        self.progress = ttk.Progressbar(frame, length=400, mode='determinate')
        self.progress.pack(pady=5)
    
    def setup_graph(self):
        try:
            config = configparser.ConfigParser()
            config.read(['config.cfg', 'config.dev.cfg'])
            azure_settings = config['azure']
            
            # Create Graph instance without callback first
            self.graph = Graph(azure_settings)
            # Set the callback after the Graph object is created
            self.graph.set_device_code_callback(self.show_device_code)
        except Exception as e:
            messagebox.showerror("Configuration Error", f"Failed to load configuration: {str(e)}")
    
    def authenticate(self):
        if not self.graph:
            messagebox.showerror("Error", "Graph not initialized. Check your configuration.")
            return
        
        # Disable the button during authentication
        self.auth_button.config(state='disabled')
        self.auth_status_label.config(text="Authenticating...", foreground="orange")
        
        # Hide device code frame initially
        self.device_code_frame.pack_forget()
        
        # Run authentication in a separate thread
        thread = threading.Thread(target=self._authenticate_thread)
        thread.daemon = True
        thread.start()
    
    def _authenticate_thread(self):
        try:
            # This will trigger the device code flow
            loop = asyncio.new_event_loop()
            asyncio.set_event_loop(loop)
            
            user = loop.run_until_complete(self.graph.get_user())
            
            # Update UI from main thread
            self.root.after(0, self._authentication_success, user)
            
        except Exception as e:
            self.root.after(0, self._authentication_error, str(e))
    
    def _authentication_success(self, user):
        self.user_authenticated = True
        self.auth_status_label.config(text="Authenticated successfully!", foreground="green")
        self.auth_button.config(state='normal', text="Re-authenticate")
        
        # Hide device code frame on success
        self.device_code_frame.pack_forget()
        
        # Display user info
        self.user_info_text.config(state='normal')
        self.user_info_text.delete(1.0, tk.END)
        user_info = f"Hello, {user.display_name}\n"
        user_info += f"Email: {user.mail or user.user_principal_name}\n"
        self.user_info_text.insert(1.0, user_info)
        self.user_info_text.config(state='disabled')
        
        # Enable send button if other conditions are met
        self._update_send_button_state()
    
    def _authentication_error(self, error_msg):
        self.auth_status_label.config(text="Authentication failed", foreground="red")
        self.auth_button.config(state='normal')
        self.device_code_frame.pack_forget()
        messagebox.showerror("Authentication Error", f"Failed to authenticate: {error_msg}")
    
    def browse_input_file(self):
        filename = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.file_entry.delete(0, tk.END)
            self.file_entry.insert(0, filename)
            self.input_file = filename
            self._update_send_button_state()
    
    def load_message_file(self):
        filename = filedialog.askopenfilename(
            title="Select Message File",
            filetypes=[("Text files", "*.txt"), ("HTML files", "*.html"), ("All files", "*.*")]
        )
        if filename:
            try:
                with open(filename, 'r', encoding='utf-8') as file:
                    content = file.read()
                    self.message_text.delete(1.0, tk.END)
                    self.message_text.insert(1.0, content)
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load file: {str(e)}")
    
    def _update_send_button_state(self):
        if (self.user_authenticated and 
            self.file_entry.get().strip() and 
            self.subject_entry.get().strip() and 
            self.message_text.get(1.0, tk.END).strip()):
            self.send_button.config(state='normal')
        else:
            self.send_button.config(state='disabled')
    
    def preview_emails(self):
        try:
            input_file = self.file_entry.get()
            subject = self.subject_entry.get()
            message = self.message_text.get(1.0, tk.END)
            
            if not all([input_file, subject, message.strip()]):
                messagebox.showwarning("Warning", "Please fill in all fields before previewing.")
                return
            
            # Load Excel file
            df = pd.read_excel(input_file)
            
            # Extract variables from message
            pattern = r'\{(.*?)\}'
            variables = re.findall(pattern, message)
            
            # Generate preview
            preview_content = f"Subject: {subject}\n\n"
            preview_content += f"Found {len(df)} recipients\n"
            preview_content += f"Variables to replace: {variables}\n"
            preview_content += f"Format: {'HTML' if self.html_enabled.get() else 'Plain Text'}\n\n"
            
            # Show first few examples
            for i, (index, row) in enumerate(df.iterrows()):
                if i >= 3:  # Show only first 3 examples
                    preview_content += f"... and {len(df) - 3} more emails\n"
                    break
                
                try:
                    variables_dict = {}
                    for var in variables:
                        if var in row:
                            variables_dict[var] = str(row[var])
                    
                    personalized_message = message.format(**variables_dict)
                    
                    # Get recipient email
                    recipient_email = row.get("email", "No email column found")
                    
                    preview_content += f"--- Email {i+1} ---\n"
                    preview_content += f"To: {recipient_email}\n"
                    
                    # Convert line breaks to <br> tags for preview if HTML is enabled
                    if self.html_enabled.get():
                        preview_message = self.convert_line_breaks_to_html(personalized_message)
                        preview_content += f"HTML Message: {preview_message[:150]}...\n\n"
                    else:
                        preview_content += f"Message: {personalized_message[:150]}...\n\n"
                    
                except Exception as e:
                    preview_content += f"Error processing row {i+1}: {str(e)}\n\n"
            
            self.preview_text.config(state='normal')
            self.preview_text.delete(1.0, tk.END)
            self.preview_text.insert(1.0, preview_content)
            self.preview_text.config(state='disabled')
            
        except Exception as e:
            messagebox.showerror("Preview Error", f"Failed to generate preview: {str(e)}")
    
    def send_emails(self):
        if not self.user_authenticated:
            messagebox.showerror("Error", "Please authenticate first.")
            return
        
        # Confirm before sending
        format_type = "HTML" if self.html_enabled.get() else "plain text"
        if not messagebox.askyesno("Confirm", f"Are you sure you want to send all emails in {format_type} format?"):
            return
        
        # Disable send button during sending
        self.send_button.config(state='disabled')
        
        # Run sending in separate thread
        thread = threading.Thread(target=self._send_emails_thread)
        thread.daemon = True
        thread.start()
    
    def _send_emails_thread(self):
        try:
            loop = asyncio.new_event_loop()
            asyncio.set_event_loop(loop)
            
            input_file = self.file_entry.get()
            subject = self.subject_entry.get()
            message = self.message_text.get(1.0, tk.END)
            is_html = self.html_enabled.get()
            
            # Load Excel file
            df = pd.read_excel(input_file)
            
            # Extract variables
            pattern = r'\{(.*?)\}'
            variables = re.findall(pattern, message)
            
            total_emails = len(df)
            sent_count = 0
            
            self.root.after(0, lambda: self.progress.config(maximum=total_emails))
            
            for index, row in df.iterrows():
                try:
                    # Update progress
                    self.root.after(0, lambda: self.progress_var.set(f"Sending email {sent_count + 1} of {total_emails}"))
                    
                    # Prepare variables
                    variables_dict = {}
                    for var in variables:
                        if var in row:
                            variables_dict[var] = str(row[var])
                    
                    # Replace variables in message
                    personalized_message = message.format(**variables_dict)
                    
                    # Convert line breaks to <br> tags if HTML is enabled
                    if is_html:
                        personalized_message = self.convert_line_breaks_to_html(personalized_message)
                    
                    recipient_email = row["email"]
                    
                    # Send email with HTML flag
                    loop.run_until_complete(self.graph.send_mail(subject, personalized_message, recipient_email, is_html))
                    
                    sent_count += 1
                    self.root.after(0, lambda: self.progress.config(value=sent_count))
                    
                except Exception as e:
                    print(f"Error sending email to {row.get('email', 'unknown')}: {str(e)}")
                    continue
            
            # Update UI on completion
            self.root.after(0, self._sending_completed, sent_count, total_emails)
            
        except Exception as e:
            self.root.after(0, self._sending_error, str(e))
    
    def _sending_completed(self, sent_count, total_emails):
        self.progress_var.set(f"Completed: {sent_count}/{total_emails} emails sent")
        self.send_button.config(state='normal')
        messagebox.showinfo("Success", f"Successfully sent {sent_count} out of {total_emails} emails!")
    
    def _sending_error(self, error_msg):
        self.progress_var.set("Error occurred during sending")
        self.send_button.config(state='normal')
        messagebox.showerror("Sending Error", f"Failed to send emails: {error_msg}")
    
    def show_device_code(self, verification_uri, user_code, expires_in):
        """Callback function to display device code in GUI"""
        self.device_code = user_code
        self.verification_uri = verification_uri
        
        # Update UI from main thread
        self.root.after(0, self._display_device_code, verification_uri, user_code, expires_in)
    
    def _display_device_code(self, verification_uri, user_code, expires_in):
        """Display device code information in the GUI"""
        self.device_code_frame.pack(pady=10, fill='x', padx=20)
        
        instructions = f"""To complete authentication:

1. Go to: {verification_uri}
2. Enter this code: {user_code}
3. Complete the sign-in process

Code expires in {expires_in} seconds

The browser should open automatically, but you can also click 'Open Login Page' below.
After entering the code in your browser, wait for authentication to complete."""
        
        self.device_code_text.config(state='normal')
        self.device_code_text.delete(1.0, tk.END)
        self.device_code_text.insert(1.0, instructions)
        self.device_code_text.config(state='disabled')
        
        # Enable buttons
        self.copy_code_button.config(state='normal')
        self.open_browser_button.config(state='normal')
        
        # Automatically try to open browser
        try:
            webbrowser.open(verification_uri)
        except:
            pass  # If browser fails to open, user can click the button
    
    def copy_device_code(self):
        """Copy device code to clipboard"""
        if self.device_code:
            self.root.clipboard_clear()
            self.root.clipboard_append(self.device_code)
            messagebox.showinfo("Copied", f"Device code '{self.device_code}' copied to clipboard!")
    
    def open_login_url(self):
        """Open the login URL in browser"""
        if self.verification_uri:
            try:
                webbrowser.open(self.verification_uri)
                messagebox.showinfo("Browser Opened", "Login page opened in your browser.")
            except Exception as e:
                messagebox.showerror("Error", f"Could not open browser: {str(e)}")
                messagebox.showinfo("Manual Login", f"Please manually go to: {self.verification_uri}")
    
    def convert_line_breaks_to_html(self, text):
        """
        Convert regular line breaks to HTML <br> tags for HTML emails
        Also handles double line breaks for paragraph spacing
        """
        # First, handle double line breaks (empty lines) -> convert to paragraph breaks
        text = text.replace('\n\n', '</p><p>')
        
        # Then convert single line breaks to <br> tags
        text = text.replace('\n', '<br>')
        
        # If we have paragraph breaks, wrap the whole thing in <p> tags
        if '</p><p>' in text:
            text = '<p>' + text + '</p>'
        
        return text
    
    def run(self):
        # Setup graph after everything is initialized
        self.setup_graph()
        
        # Bind events to update send button state
        self.file_entry.bind('<KeyRelease>', lambda e: self._update_send_button_state())
        self.subject_entry.bind('<KeyRelease>', lambda e: self._update_send_button_state())
        self.message_text.bind('<KeyRelease>', lambda e: self._update_send_button_state())
        
        self.root.mainloop()

def main():
    root = tk.Tk()
    app = EmailGUI(root)
    app.run()

if __name__ == "__main__":
    main()