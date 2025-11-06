import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkcalendar import DateEntry
import psycopg2
import pandas as pd
import os
import datetime
import pickle
import platform
import subprocess
import socket


class MainApplication:
    def __init__(self, root):
        self.root = root
        self.root.title("Data Processing Application")
        self.root.geometry("1200x700")
        self.root.configure(bg='white')
        
        # Show front page initially
        self.show_front_page()
    
    def show_front_page(self):
        """Show the front page with two main options"""
        # Clear the window
        for widget in self.root.winfo_children():
            widget.destroy()
        
        # Create main frame
        main_frame = tk.Frame(self.root, bg='white')
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Title
        title_label = tk.Label(main_frame, text="Data Processing Application", 
                              font=('Arial', 24, 'bold'), bg='white', fg='#2196F3')
        title_label.pack(pady=50)
        
        # Buttons frame
        buttons_frame = tk.Frame(main_frame, bg='white')
        buttons_frame.pack(expand=True)
        
        # SLA Extraction Button
        sla_button = tk.Button(buttons_frame, text="SLA Extraction", 
                             command=self.open_sla_extraction,
                             bg='#4CAF50', fg='white',
                             font=('Arial', 16, 'bold'),
                             bd=0, padx=40, pady=20,
                             activebackground='#66BB6A',
                             activeforeground='white')
        sla_button.pack(pady=20)
        
        # Bind hover effects
        sla_button.bind("<Enter>", lambda e: sla_button.config(bg='#66BB6A'))
        sla_button.bind("<Leave>", lambda e: sla_button.config(bg='#4CAF50'))
        
        # Alarm Report Button
        alarm_button = tk.Button(buttons_frame, text="ALARM Report", 
                               command=self.open_alarm_report,
                               bg='#FF9800', fg='white',
                               font=('Arial', 16, 'bold'),
                               bd=0, padx=40, pady=20,
                               activebackground='#FFB74D',
                               activeforeground='white')
        alarm_button.pack(pady=20)
        
        # Bind hover effects
        alarm_button.bind("<Enter>", lambda e: alarm_button.config(bg='#FFB74D'))
        alarm_button.bind("<Leave>", lambda e: alarm_button.config(bg='#FF9800'))
    
    def open_sla_extraction(self):
        """Open SLA Extraction module"""
        # Clear the window
        for widget in self.root.winfo_children():
            widget.destroy()
        
        # Create SLA Extraction instance
        self.sla_app = DBDataFetcher(self.root, self.show_front_page)
    
    def open_alarm_report(self):
        """Open Alarm Report module"""
        # Clear the window
        for widget in self.root.winfo_children():
            widget.destroy()
        
        # Create Alarm Report instance
        self.alarm_app = AlarmReportApp(self.root, self.show_front_page)
class DBDataFetcher:
    def __init__(self, root, go_back_callback):
        self.root = root
        self.go_back_callback = go_back_callback
        self.root.title("SLA Extraction")
        self.root.geometry("1200x700")
        self.root.configure(bg='white')
        
        # Style configuration
        self.style = ttk.Style()
        self.style.configure('TFrame', background='MediumAquamarine')
        self.style.configure('TLabel', background='white', font=('Arial', 10))
        self.style.configure('TRadiobutton', background='white')
        self.style.configure('TCheckbutton', background='white')
        
        # Configure custom button styles
        self.style.configure('Flat.TButton', 
                           font=('Arial', 10, 'bold'),
                           borderwidth=0,
                           relief='flat',
                           padding=10,
                           foreground='white',
                           background='#4CAF50')  # Green color
        
        self.style.map('Flat.TButton',
                      foreground=[('pressed', 'white'), ('active', 'white')],
                      background=[('pressed', '#45a049'), ('active', '#66BB6A')])
        
        self.style.configure('BlueFlat.TButton', 
                           font=('Arial', 10, 'bold'),
                           borderwidth=0,
                           relief='flat',
                           padding=10,
                           foreground='white',
                           background='#2196F3')  # Blue color
        
        self.style.map('BlueFlat.TButton',
                      foreground=[('pressed', 'white'), ('active', 'white')],
                      background=[('pressed', '#1976D2'), ('active', '#42A5F5')])
        
        # Main frames
        self.button_frame = ttk.Frame(root, width=500, padding="10")
        self.button_frame.pack(side=tk.LEFT, fill=tk.Y, expand=False)
        
        self.log_frame = ttk.Frame(root, padding="10")
        self.log_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        
        # Log text widget
        self.log_text = tk.Text(self.log_frame, wrap=tk.WORD, width=80, height=30, 
                               font=('Consolas', 10), bg='black', fg='white')
        self.log_text.pack(fill=tk.BOTH, expand=True)
        
        # Scrollbar for log
        scrollbar = ttk.Scrollbar(self.log_frame, command=self.log_text.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.config(yscrollcommand=scrollbar.set)
        
        # Add widgets to button frame
        self.create_widgets()
        
        # Initialize variables
        self.excel_data = None
        self.filtered_data = None
        self.loaded_data = None
        self.vpn_connected = False
        
        # # Load previous data if exists
        # self.load_previous_data()
    
    def log_message(self, message):
        """Add message to log with timestamp"""
        timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.log_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.log_text.see(tk.END)
        self.root.update()
    
    def create_widgets(self):
        """Create all GUI widgets"""
        # Go Back Button (top right)
        go_back_button = tk.Button(self.button_frame, text="← Go Back", 
                                 command=self.go_back_callback,
                                 bg='#f44336', fg='white',
                                 font=('Arial', 10, 'bold'),
                                 bd=0, padx=15, pady=5,
                                 activebackground='#d32f2f',
                                 activeforeground='white')
        go_back_button.grid(row=0, column=2, sticky=tk.E, pady=5)
        
        # Bind hover effects
        go_back_button.bind("<Enter>", lambda e: go_back_button.config(bg='#d32f2f'))
        go_back_button.bind("<Leave>", lambda e: go_back_button.config(bg='#f44336'))
        
        # Title
        title_label = ttk.Label(self.button_frame, text="SLA Data Extraction", 
                              font=('Arial', 14, 'bold'))
        title_label.grid(row=1, column=0, columnspan=2, pady=10)
        
        # VPN Check Button
        vpn_button = tk.Button(self.button_frame, text="Check VPN Connection", 
                              command=self.check_vpn, 
                              bg='#2196F3', fg='white',
                              font=('Arial', 10, 'bold'),
                              bd=0, padx=20, pady=10,
                              activebackground='#42A5F5',
                              activeforeground='white')
        vpn_button.grid(row=2, column=0, columnspan=2, pady=5, sticky=tk.EW)
        
        # Bind hover effects
        vpn_button.bind("<Enter>", lambda e: vpn_button.config(bg='#42A5F5'))
        vpn_button.bind("<Leave>", lambda e: vpn_button.config(bg='#2196F3'))
        
        # Fetch Data Option
        self.fetch_var = tk.StringVar(value="NO")
        fetch_label = ttk.Label(self.button_frame, text="Sync Data:")
        fetch_label.grid(row=3, column=0, sticky=tk.W, pady=5)
        
        fetch_yes = ttk.Radiobutton(self.button_frame, text="YES", variable=self.fetch_var, 
                                   value="YES", command=self.toggle_fetch_options)
        fetch_yes.grid(row=3, column=1, sticky=tk.W, pady=5)
        
        fetch_no = ttk.Radiobutton(self.button_frame, text="NO", variable=self.fetch_var, 
                                  value="NO", command=self.toggle_fetch_options)
        fetch_no.grid(row=3, column=2, sticky=tk.W, pady=5)
        
        # Container frame for options that should be hidden when fetch is NO
        self.options_frame = ttk.Frame(self.button_frame)
        self.options_frame.grid(row=4, column=0, columnspan=3, sticky=tk.EW)
        
        # Load Excel Button
        excel_button = tk.Button(self.options_frame, text="Select File", 
                               command=self.load_excel, 
                               bg='#2196F3', fg='white',
                               font=('Arial', 10, 'bold'),
                               bd=0, padx=20, pady=10,
                               activebackground='#42A5F5',
                               activeforeground='white')
        excel_button.grid(row=0, column=0, columnspan=2, pady=5, sticky=tk.EW)
        
        # Bind hover effects
        excel_button.bind("<Enter>", lambda e: excel_button.config(bg='#42A5F5'))
        excel_button.bind("<Leave>", lambda e: excel_button.config(bg='#2196F3'))
        
        # Meter Type Dropdown
        self.meter_type_var = tk.StringVar()
        meter_type_label = ttk.Label(self.options_frame, text="Meter Type:")
        meter_type_label.grid(row=1, column=0, sticky=tk.W, pady=5)
        
        self.meter_type_combo = ttk.Combobox(self.options_frame, textvariable=self.meter_type_var, 
                                           values=["SAT1", "SAT2", "SAT3", "SAT4", "SAT5", "ALLSAT"],
                                           state="readonly")
        self.meter_type_combo.grid(row=1, column=1, columnspan=2, sticky=tk.EW, pady=5)
        self.meter_type_combo.set("ALLSAT")
        
        # HES Type Dropdown
        self.hes_type_var = tk.StringVar()
        hes_type_label = ttk.Label(self.options_frame, text="HES Type:")
        hes_type_label.grid(row=2, column=0, sticky=tk.W, pady=5)
        
        self.hes_type_combo = ttk.Combobox(self.options_frame, textvariable=self.hes_type_var, 
                                         values=["BCITS", "Cyan", "Crystal", "ALL"],
                                         state="readonly")
        self.hes_type_combo.grid(row=2, column=1, columnspan=2, sticky=tk.EW, pady=5)
        self.hes_type_combo.set("ALL")
        
        # Data Type Dropdown
        self.data_type_var = tk.StringVar()
        data_type_label = ttk.Label(self.options_frame, text="Data Type:")
        data_type_label.grid(row=3, column=0, sticky=tk.W, pady=5)
        
        self.data_type_combo = ttk.Combobox(self.options_frame, textvariable=self.data_type_var, 
                                          values=["Meter-wise", "Day-wise"],
                                          state="readonly")
        self.data_type_combo.grid(row=3, column=1, columnspan=2, sticky=tk.EW, pady=5)
        self.data_type_combo.set("Meter-wise")
        
        # SLA Type Dropdown
        self.sla_type_var = tk.StringVar()
        sla_type_label = ttk.Label(self.options_frame, text="SLA Type:")
        sla_type_label.grid(row=4, column=0, sticky=tk.W, pady=5)
        
        self.sla_type_combo = ttk.Combobox(self.options_frame, textvariable=self.sla_type_var, 
                                         values=["BLP", "DLP", "ALL"],
                                         state="readonly")
        self.sla_type_combo.grid(row=4, column=1, columnspan=2, sticky=tk.EW, pady=5)
        self.sla_type_combo.set("BLP")
        
        # Date Selection
        date_frame = ttk.Frame(self.options_frame)
        date_frame.grid(row=5, column=0, columnspan=3, pady=5, sticky=tk.EW)
        
        from_date_label = ttk.Label(date_frame, text="From Date:")
        from_date_label.grid(row=0, column=0, padx=5)
        
        self.from_date_entry = ttk.Entry(date_frame, width=12)
        self.from_date_entry.grid(row=0, column=1, padx=5)
        self.from_date_entry.insert(0, datetime.datetime.now().strftime("%Y-%m-%d"))
        
        to_date_label = ttk.Label(date_frame, text="To Date:")
        to_date_label.grid(row=0, column=2, padx=5)
        
        self.to_date_entry = ttk.Entry(date_frame, width=12)
        self.to_date_entry.grid(row=0, column=3, padx=5)
        self.to_date_entry.insert(0, datetime.datetime.now().strftime("%Y-%m-%d"))
        
        # Run Process Button
        run_button = tk.Button(self.button_frame, text="Run Process", 
                             command=self.run_process, 
                             bg='#4CAF50', fg='white',
                             font=('Arial', 10, 'bold'),
                             bd=0, padx=20, pady=10,
                             activebackground='#66BB6A',
                             activeforeground='white')
        run_button.grid(row=5, column=0, columnspan=3, pady=20, sticky=tk.EW)
        
        # Bind hover effects
        run_button.bind("<Enter>", lambda e: run_button.config(bg='#66BB6A'))
        run_button.bind("<Leave>", lambda e: run_button.config(bg='#4CAF50'))
        
        # Initially hide options frame if fetch is NO
        self.toggle_fetch_options()
    
    def toggle_fetch_options(self):
        """Show/hide fetch options based on selection"""
        if self.fetch_var.get() == "YES":
            self.options_frame.grid()
        else:
            self.options_frame.grid_remove()
    
    def check_vpn(self):
        """Check VPN connection by testing database server connectivity"""
        self.log_message("Checking VPN connection...")
        
        host = "DB IP"
        port = 6412  # PostgreSQL port
        
        try:
            # Create a socket connection
            s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
            s.settimeout(5)  # 5-second timeout
            
            # Attempt connection
            s.connect((host, port))
            s.close()
            
            self.log_message("VPN connected successfully!")
            self.vpn_connected = True
            
        except socket.timeout:
            self.log_message("VPN connection timeout - server not responding")
            self.vpn_connected = False
            
        except ConnectionRefusedError:
            self.log_message("VPN connection refused - server may be down")
            self.vpn_connected = False
            
        except socket.gaierror:
            self.log_message("VPN hostname resolution failed - check DNS or VPN")
            self.vpn_connected = False
            
        except Exception as e:
            self.log_message(f"VPN check error: {str(e)}")
            self.vpn_connected = False
        
        
    
    def load_excel(self):
        """Load Excel file and save to local data_selve.dat"""
        file_path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=(("Excel files", "*.xlsx *.xls"), ("All files", "*.*"))
        )
        
        if file_path:
            try:
                self.log_message(f"Loading Excel file: {file_path}")
                self.excel_data = pd.read_excel(file_path)
                
                # Check required columns
                required_columns = [
                    'Meter Serial Number',
                    'SAT_No', 'IP', 'HES'
                ]
                
                missing_cols = [col for col in required_columns if col not in self.excel_data.columns]
                
                if missing_cols:
                    self.log_message(f"Error: Missing columns in Excel: {', '.join(missing_cols)}")
                    messagebox.showerror("Error", f"Missing columns in Excel: {', '.join(missing_cols)}")
                    return
                
                # Save to local file
                with open('data_selve.dat', 'wb') as f:
                    pickle.dump(self.excel_data, f)
                
                self.log_message(f"Total records loaded: {len(self.excel_data)}")
                
            except Exception as e:
                self.log_message(f"Error loading Excel file: {str(e)}")
                messagebox.showerror("Error", f"Failed to load Excel file: {str(e)}")
    
    def load_previous_data(self):
        """Load previously saved data if exists"""
        if os.path.exists('data_selve.dat'):
            try:
                with open('data_selve.dat', 'rb') as f:
                    self.excel_data = pickle.load(f)
                    self.log_message(f"Loaded previous data with {len(self.excel_data)} records")
            except Exception as e:
                self.log_message(f"Error loading previous data: {str(e)}")
    
    def filter_data(self):
        """Filter data based on selected options"""
        if self.excel_data is None:
            self.log_message("No data available. Please load Excel file first.")
            return None
        
        self.filtered_data = self.excel_data.copy()
        
        # Filter by Meter Type
        meter_type = self.meter_type_var.get()
        if meter_type != "ALLSAT":
            self.filtered_data = self.filtered_data[self.filtered_data['SAT_No'] == meter_type]
            self.log_message(f"Filtered by Meter Type: {meter_type}. Records: {len(self.filtered_data)}")
        
        # Filter by HES Type
        hes_type = self.hes_type_var.get()
        if hes_type != "ALL":
            self.filtered_data = self.filtered_data[self.filtered_data['HES'] == hes_type]
            self.log_message(f"Filtered by HES Type: {hes_type}. Records: {len(self.filtered_data)}")
        
        return self.filtered_data
    
    def get_meter_numbers(self):
        """Get meter numbers in required format for SQL query"""
        if self.filtered_data is None:
            self.log_message("No filtered data available.")
            return "('')"
        
        meter_numbers = self.filtered_data['Meter Serial Number'].unique()
        formatted_numbers = ",\n".join([f"'{num}'" for num in meter_numbers])
        return f"({formatted_numbers})"
    
    def connect_db(self):
        """Connect to database using credentials"""
        Project = {
            'MSEDCL': {
                'IP': '',
                'Port': '',
                'uid': 'DB USERNAME',
                'pwd': 'DB PASSWORD',
                'SLA': 'DB NAME OR SCHEMA NAME',
            }
        }
        
        Prj_in = 'MSEDCL'
        Module = 'SLA'
        
        DBIP = Project[Prj_in]['IP']
        DBPort = Project[Prj_in]['Port']
        DBUID = Project[Prj_in]['uid']
        DBPwd = Project[Prj_in]['pwd']
        BaseDB = Project[Prj_in][Module]
        
        try:
            self.log_message("Connecting to database...")
            conn = psycopg2.connect(
                host=DBIP, port=DBPort, database=BaseDB,
                user=DBUID, password=DBPwd
            )
            cur = conn.cursor()
            self.log_message("Database connected successfully!")
            return cur, conn
        except (Exception, psycopg2.DatabaseError) as error:
            self.log_message(f'DB Connection Failed. Error: {error}')
            return None, None
    
    def execute_query(self, query, batch_size=1000):
        """Execute SQL query and return results in batches"""
        cur, conn = self.connect_db()
        if cur is None:
            return None
        
        try:
            data_type = self.data_type_var.get()
            from_date = self.from_date_entry.get()
            to_date = self.to_date_entry.get()
            
            # Convert to_date to datetime and add one day for query
            to_date_dt = datetime.datetime.strptime(to_date, "%Y-%m-%d") + datetime.timedelta(days=1)
            query_to_date = to_date_dt.strftime("%Y-%m-%d")
            
            # For day-wise data, we'll process date by date
            if data_type == "Day-wise":
                # Convert string dates to datetime objects
                start_date = datetime.datetime.strptime(from_date, "%Y-%m-%d")
                end_date = datetime.datetime.strptime(to_date, "%Y-%m-%d")
                
                all_data = []
                columns = None
                current_date = start_date
                total_days = (end_date - start_date).days + 1
                processed_days = 0
                
                while current_date <= end_date:
                    date_str = current_date.strftime("%Y-%m-%d")
                    self.log_message(f"\nProcessing date: {date_str}")
                    
                    # Modify query for the current date
                    date_query = query.replace(
                        f"report_date >= '{from_date}' and report_date < '{query_to_date}'",
                        f"report_date = '{date_str}'"
                    )
                    
                    # First get count for this date
                    count_query = f"SELECT COUNT(*) FROM ({date_query}) as subquery"
                    cur.execute(count_query)
                    date_records = cur.fetchone()[0]
                    
                    if date_records == 0:
                        self.log_message(f"No data for {date_str}")
                        current_date += datetime.timedelta(days=1)
                        processed_days += 1
                        continue
                    
                    # Fetch all data for this date at once (no batching)
                    self.log_message(f"Fetching all {date_records} records for {date_str}")
                    cur.execute(date_query)
                    date_data = cur.fetchall()
                    
                    # Get column names only once
                    if columns is None:
                        columns = [desc[0] for desc in cur.description]
                    
                    all_data.extend(date_data)
                    processed_days += 1
                    current_date += datetime.timedelta(days=1)
                    
                    # Update overall progress
                    self.log_message(f"\nOverall progress: {processed_days}/{total_days} days processed ({processed_days/total_days:.1%})")
                
                # Create DataFrame from all dates
                df = pd.DataFrame(all_data, columns=columns) if all_data else pd.DataFrame()
                
            else:
                # For meter-wise data, use the original batch processing
                self.log_message("Executing query in batches...")
                
                # First get total count of records
                count_query = f"SELECT COUNT(*) FROM ({query}) as subquery"
                cur.execute(count_query)
                total_records = cur.fetchone()[0]
                
                if total_records == 0:
                    self.log_message("No data returned for the query.")
                    return pd.DataFrame()
                
                # Initialize variables for batch fetching
                offset = 0
                all_data = []
                columns = None
                batch_count = 1
                
                # Process in batches
                while offset < total_records:
                    batch_query = f"{query} LIMIT {batch_size} OFFSET {offset}"
                    
                    cur.execute(batch_query)
                    batch_data = cur.fetchall()
                    
                    # Get column names only once
                    if columns is None:
                        columns = [desc[0] for desc in cur.description]
                    
                    all_data.extend(batch_data)
                    
                    # Show simplified progress message
                    batch_records = len(batch_data)
                    self.log_message(f"Data Received for Lot {batch_count} : {batch_records}, Total Count : {total_records}")
                    
                    offset += batch_size
                    batch_count += 1
                
                # Create DataFrame from all batches
                df = pd.DataFrame(all_data, columns=columns)
            
            self.log_message(f"Query executed successfully. Returned {len(df)} records.")
            return df
            
        except (Exception, psycopg2.DatabaseError) as error:
            self.log_message(f'Query execution failed. Error: {error}')
            return None
        finally:
            cur.close()
            conn.close()
    
    def get_query(self, sla_type):
        """Get the appropriate query based on selections"""
        data_type = self.data_type_var.get()
        from_date = self.from_date_entry.get()
        to_date = self.to_date_entry.get()
        meter_numbers = self.get_meter_numbers()
        
        # Convert to_date to datetime and add one day for query
        to_date_dt = datetime.datetime.strptime(to_date, "%Y-%m-%d") + datetime.timedelta(days=1)
        query_to_date = to_date_dt.strftime("%Y-%m-%d")
        
        if data_type == "Meter-wise" and sla_type == "BLP":
            base_query = f"""
            select meter_number,hes_name,sum(ls_tcount_first_timeslot) as H8,
            sum(ls_tcount_second_timeslot) as H12,sum(ls_tcount_third_timeslot) as H24 
            from unified_hes.uni_ca_agg_load_data 
            where report_date >= '{from_date}' and report_date < '{query_to_date}'
            and meter_number in {meter_numbers}
            group by meter_number,hes_name
            """
        elif data_type == "Day-wise" and sla_type == "BLP":
            base_query = f"""
            select meter_number,hes_name,report_date,
            sum(ls_tcount_first_timeslot) as H8,sum(ls_tcount_second_timeslot) as H12,
            sum(ls_tcount_third_timeslot) as H24 from unified_hes.uni_ca_agg_load_data 
            where report_date >= '{from_date}' and report_date < '{query_to_date}'
            and meter_number in {meter_numbers}
            group by meter_number,hes_name,report_date
            """
        elif data_type == "Meter-wise" and sla_type == "DLP":
            base_query = f"""
            select meter_number, hes_name, count(*) as h24 from unified_hes.uni_agg_daily_data
            where time_period = 'M+24h' 
            and report_date >= '{from_date}' and report_date < '{query_to_date}'
            and meter_number in {meter_numbers}
            group by meter_number, hes_name
            """
        elif data_type == "Day-wise" and sla_type == "DLP":
            base_query = f"""
            select meter_number, hes_name,report_date, count(*) as h24 from unified_hes.uni_agg_daily_data
            where time_period = 'M+24h' 
            and report_date >= '{from_date}' and report_date < '{query_to_date}'
            and meter_number in {meter_numbers}
            group by meter_number, hes_name,report_date
            """
        else:
            self.log_message("Invalid combination of Data Type and SLA Type")
            return None
        
        return base_query
    
    def save_results(self, df, sla_type):
        """Save results to Excel file or CSV if too large for Excel"""
        if df is None or df.empty:
            self.log_message(f"No {sla_type} data to save.")
            return
        
        # Add SAT_No column from filtered data
        if self.filtered_data is not None:
            sat_mapping = self.filtered_data.set_index('Meter Serial Number')['SAT_No'].to_dict()
            df['SAT_No'] = df['meter_number'].map(sat_mapping)
        
        data_type = self.data_type_var.get()
        
        if data_type == "Meter-wise":
            data_type_str = "METER"
        else:
            data_type_str = "DAY"
        
        base_filename = f"{sla_type}_RAW_{data_type_str}_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}"
        
        try:
            # Check if data exceeds Excel row limit
            if len(df) > 1048576:
                # Save as CSV
                filename = f"{base_filename}.csv"
                df.to_csv(filename, index=False)
                self.log_message(f"Data too large for Excel ({len(df)} rows). {sla_type} results saved to CSV: {filename}")
            else:
                # Save as Excel
                filename = f"{base_filename}.xlsx"
                df.to_excel(filename, index=False)
                self.log_message(f"{sla_type} results saved to Excel: {filename}")
                
            # Also save to data_selve.dat
            with open('data_selve.dat', 'wb') as f:
                pickle.dump(self.excel_data, f)  # Save the original Excel data, not the query results
        except Exception as e:
            self.log_message(f"Error saving {sla_type} results: {str(e)}")
    
    def load_all_data_files(self):
        """Load all available data files and display record counts"""
        self.log_message("\nLoading all available data files...")
        
        # First load the most recent Excel data from data_selve.dat
        if os.path.exists('data_selve.dat'):
            try:
                with open('data_selve.dat', 'rb') as f:
                    self.excel_data = pickle.load(f)
                    self.log_message(f"Loaded Excel Data: {len(self.excel_data)} records")
            except Exception as e:
                self.log_message(f"Error loading Excel data: {str(e)}")
                self.excel_data = None
        
        # Dictionary to store loaded data and counts
        data_files = {
            'BLP_RAW_DAY': None,
            'BLP_RAW_METER': None,
            'DLP_RAW_DAY': None,
            'DLP_RAW_METER': None
        }
        
        # Find all matching files in directory
        files = os.listdir()
        
        # Find the most recent files for each type
        for file_type in data_files:
            # Find all files matching the pattern
            matching_files = [f for f in files if f.startswith(file_type)]
            
            if matching_files:
                # Get the most recent file by creation time
                latest_file = max(matching_files, key=lambda f: os.path.getctime(f))
                data_files[file_type] = latest_file
        
        # Load each file and count records
        for file_type, file_path in data_files.items():
            if file_path and os.path.exists(file_path):
                try:
                    if file_path.endswith('.xlsx'):
                        data = pd.read_excel(file_path)
                    elif file_path.endswith('.csv'):
                        data = pd.read_csv(file_path)
                    else:
                        continue
                    
                    self.log_message(f"Loaded {file_type}: {len(data)} records")
                    
                except Exception as e:
                    self.log_message(f"Error loading {file_type}: {str(e)}")
            else:
                self.log_message(f"No file found for {file_type}")
    
    def find_latest_file(self, prefix):
        """Find the latest file with given prefix"""
        files = os.listdir()
        matching_files = [f for f in files if f.startswith(prefix)]
        
        if matching_files:
            # Get the most recent file by creation time
            latest_file = max(matching_files, key=lambda f: os.path.getctime(f))
            return latest_file
        return None
    
    def load_raw_data(self, file_type):
        """Load raw data from file"""
        filename = self.find_latest_file(file_type)
        if filename:
            try:
                if filename.endswith('.xlsx'):
                    return pd.read_excel(filename)
                elif filename.endswith('.csv'):
                    return pd.read_csv(filename)
            except Exception as e:
                self.log_message(f"Error loading {file_type}: {str(e)}")
        return None
    
    def create_processed_data_blp_meter_wise(self):
        """Create process data BLP meter wise sheet"""
        self.log_message("Creating process data BLP meter wise sheet...")
        
        # Get base data from filtered excel data
        if self.filtered_data is None or self.filtered_data.empty:
            self.log_message("No filtered data available for BLP meter wise processing")
            return None
        
        # Create base dataframe from filtered data
        base_df = self.filtered_data[['Meter Serial Number', 'HES', 'SAT_No', 'IP']].copy()
        base_df.rename(columns={'Meter Serial Number': 'meter_number', 'HES': 'hes_name', 'SAT_No': 'SATNo'}, inplace=True)
        
        # Add fixed columns
        base_df['Data Type'] = 'Meter-Wise'
        base_df['SLA Type'] = 'BLP'
        base_df['FromDate'] = self.from_date_entry.get()
        base_df['To Date'] = self.to_date_entry.get()
        
        # Calculate No of Days
        from_date = datetime.datetime.strptime(self.from_date_entry.get(), "%Y-%m-%d")
        to_date = datetime.datetime.strptime(self.to_date_entry.get(), "%Y-%m-%d")
        no_of_days = (to_date - from_date).days + 1
        base_df['No of Days'] = no_of_days
        
        # Calculate Target data (No of Days * IP)
        base_df['Target data'] = base_df['No of Days'] * base_df['IP']
        
        # Load BLP RAW METER data
        blp_raw_data = self.load_raw_data('BLP_RAW_METER')
        
        if blp_raw_data is not None:
            # Map BLP data
            blp_mapping = blp_raw_data.set_index('meter_number')
            base_df['8Hrs Act'] = base_df['meter_number'].map(blp_mapping['h8']).fillna(0)
            base_df['12Hrs Act'] = base_df['meter_number'].map(blp_mapping['h12']).fillna(0)
            base_df['24Hrs Act'] = base_df['meter_number'].map(blp_mapping['h24']).fillna(0)
        else:
            self.log_message("No BLP RAW METER data found, setting Act values to 0")
            base_df['8Hrs Act'] = 0
            base_df['12Hrs Act'] = 0
            base_df['24Hrs Act'] = 0
        
        # Calculate percentages
        base_df['8Hrs %'] = ((base_df['8Hrs Act'] / base_df['Target data']) * 100).round(2)
        base_df['12Hrs %'] = ((base_df['12Hrs Act'] / base_df['Target data']) * 100).round(2)
        base_df['24Hrs %'] = ((base_df['24Hrs Act'] / base_df['Target data']) * 100).round(2)
        
        # Replace inf and nan with 0
        base_df = base_df.replace([float('inf'), -float('inf')], 0)
        base_df = base_df.fillna(0)
        
        self.log_message(f"Created BLP meter wise data with {len(base_df)} records")
        return base_df
    
    def create_processed_data_dlp_meter_wise(self):
        """Create process data DLP meter wise sheet"""
        self.log_message("Creating process data DLP meter wise sheet...")
        
        # Get base data from filtered excel data
        if self.filtered_data is None or self.filtered_data.empty:
            self.log_message("No filtered data available for DLP meter wise processing")
            return None
        
        # Create base dataframe from filtered data
        base_df = self.filtered_data[['Meter Serial Number', 'HES', 'SAT_No']].copy()
        base_df.rename(columns={'Meter Serial Number': 'meter_number', 'HES': 'hes_name', 'SAT_No': 'SATNo'}, inplace=True)
        
        # Add fixed columns for DLP
        base_df['IP'] = 1  # Always 1 for DLP meter wise
        base_df['Data Type'] = 'Meter-Wise'
        base_df['SLA Type'] = 'DLP'
        base_df['FromDate'] = self.from_date_entry.get()
        base_df['To Date'] = self.to_date_entry.get()
        
        # Calculate No of Days
        from_date = datetime.datetime.strptime(self.from_date_entry.get(), "%Y-%m-%d")
        to_date = datetime.datetime.strptime(self.to_date_entry.get(), "%Y-%m-%d")
        no_of_days = (to_date - from_date).days + 1
        base_df['No of Days'] = no_of_days
        
        # Calculate Target data (No of Days * IP = No of Days * 1)
        base_df['Target data'] = base_df['No of Days'] * base_df['IP']
        
        # Load DLP RAW METER data
        dlp_raw_data = self.load_raw_data('DLP_RAW_METER')
        
        if dlp_raw_data is not None:
            # Map DLP data
            dlp_mapping = dlp_raw_data.set_index('meter_number')
            base_df['24Hrs Act'] = base_df['meter_number'].map(dlp_mapping['h24']).fillna(0)
        else:
            self.log_message("No DLP RAW METER data found, setting Act values to 0")
            base_df['24Hrs Act'] = 0
        
        # Calculate percentage
        base_df['24Hrs %'] = ((base_df['24Hrs Act'] / base_df['Target data']) * 100).round(2)
        
        # Replace inf and nan with 0
        base_df = base_df.replace([float('inf'), -float('inf')], 0)
        base_df = base_df.fillna(0)
        
        self.log_message(f"Created DLP meter wise data with {len(base_df)} records")
        return base_df
    
    def create_processed_data_blp_day_wise(self):
        """Create process data BLP day wise sheet"""
        self.log_message("Creating process data BLP day wise sheet...")
        
        # Get base data from filtered excel data
        if self.filtered_data is None or self.filtered_data.empty:
            self.log_message("No filtered data available for BLP day wise processing")
            return None
        
        # Load BLP RAW DAY data
        blp_raw_data = self.load_raw_data('BLP_RAW_DAY')
        
        if blp_raw_data is None:
            self.log_message("No BLP RAW DAY data found")
            return None
        
        # Create base structure by expanding filtered data for each date and each meter in raw data
        all_data = []
        
        for _, meter_row in self.filtered_data.iterrows():
            meter_number = meter_row['Meter Serial Number']
            
            # Get all records for this meter from raw data
            meter_raw_data = blp_raw_data[blp_raw_data['meter_number'] == meter_number]
            
            for _, raw_row in meter_raw_data.iterrows():
                row_data = {
                    'meter_number': meter_number,
                    'hes_name': meter_row['HES'],
                    'SATNo': meter_row['SAT_No'],
                    'IP': meter_row['IP'],
                    'Data Type': 'Day-wise',
                    'SLA Type': 'BLP',
                    'FromDate': self.from_date_entry.get(),
                    'To Date': self.to_date_entry.get(),
                    'report_date': raw_row['report_date'],
                    'No of Days': 1,  # For day-wise, each record represents 1 day
                    'Target data': meter_row['IP'] * 1,  # IP * 1 day
                    '8Hrs Act': raw_row.get('h8', 0),
                    '12Hrs Act': raw_row.get('h12', 0),
                    '24Hrs Act': raw_row.get('h24', 0)
                }
                all_data.append(row_data)
        
        if not all_data:
            self.log_message("No matching data found for BLP day wise")
            return None
        
        base_df = pd.DataFrame(all_data)
        
        # Calculate percentages
        base_df['8Hrs %'] = ((base_df['8Hrs Act'] / base_df['Target data']) * 100).round(2)
        base_df['12Hrs %'] = ((base_df['12Hrs Act'] / base_df['Target data']) * 100).round(2)
        base_df['24Hrs %'] = ((base_df['24Hrs Act'] / base_df['Target data']) * 100).round(2)
        
        # Replace inf and nan with 0
        base_df = base_df.replace([float('inf'), -float('inf')], 0)
        base_df = base_df.fillna(0)
        
        self.log_message(f"Created BLP day wise data with {len(base_df)} records")
        return base_df
    
    def create_processed_data_dlp_day_wise(self):
        """Create process data DLP day wise sheet"""
        self.log_message("Creating process data DLP day wise sheet...")
        
        # Get base data from filtered excel data
        if self.filtered_data is None or self.filtered_data.empty:
            self.log_message("No filtered data available for DLP day wise processing")
            return None
        
        # Load DLP RAW DAY data
        dlp_raw_data = self.load_raw_data('DLP_RAW_DAY')
        
        if dlp_raw_data is None:
            self.log_message("No DLP RAW DAY data found")
            return None
        
        # Create base structure by expanding filtered data for each date and each meter in raw data
        all_data = []
        
        for _, meter_row in self.filtered_data.iterrows():
            meter_number = meter_row['Meter Serial Number']
            
            # Get all records for this meter from raw data
            meter_raw_data = dlp_raw_data[dlp_raw_data['meter_number'] == meter_number]
            
            for _, raw_row in meter_raw_data.iterrows():
                row_data = {
                    'meter_number': meter_number,
                    'hes_name': meter_row['HES'],
                    'SATNo': meter_row['SAT_No'],
                    'IP': 1,  # Always 1 for DLP
                    'Data Type': 'Day-wise',
                    'SLA Type': 'DLP',
                    'FromDate': self.from_date_entry.get(),
                    'To Date': self.to_date_entry.get(),
                    'report_date': raw_row['report_date'],
                    'No of Days': 1,  # For day-wise, each record represents 1 day
                    'Target data': 1,  # 1 * 1 day
                    '24Hrs Act': raw_row.get('h24', 0)
                }
                all_data.append(row_data)
        
        if not all_data:
            self.log_message("No matching data found for DLP day wise")
            return None
        
        base_df = pd.DataFrame(all_data)
        
        # Calculate percentage
        base_df['24Hrs %'] = ((base_df['24Hrs Act'] / base_df['Target data']) * 100).round(2)
        
        # Replace inf and nan with 0
        base_df = base_df.replace([float('inf'), -float('inf')], 0)
        base_df = base_df.fillna(0)
        
        self.log_message(f"Created DLP day wise data with {len(base_df)} records")
        return base_df
    
    def create_final_processed_data(self):
        """Create Final_processed_data Excel file with processed sheets"""
        self.log_message("\nStarting Final_processed_data creation...")
        
        # Filter data first
        self.filter_data()
        
        if self.filtered_data is None or self.filtered_data.empty:
            self.log_message("No data available after filtering for Final_processed_data")
            return
        
        # Get selected options
        data_type = self.data_type_var.get()
        sla_type = self.sla_type_var.get()
        
        # Create filename with timestamp
        filename = f"Final_processed_data_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        
        try:
            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                sheets_created = 0
                
                # Determine which sheets to create based on selections
                if sla_type == "BLP" or sla_type == "ALL":
                    if data_type == "Meter-wise" or data_type == "Day-wise":
                        # Create BLP meter wise sheet
                        blp_meter_df = self.create_processed_data_blp_meter_wise()
                        if blp_meter_df is not None and not blp_meter_df.empty:
                            blp_meter_df.to_excel(writer, sheet_name='process data BLP meter wise', index=False)
                            self.log_message("Added 'process data BLP meter wise' sheet")
                            sheets_created += 1
                    
                    if data_type == "Day-wise":
                        # Create BLP day wise sheet
                        blp_day_df = self.create_processed_data_blp_day_wise()
                        if blp_day_df is not None and not blp_day_df.empty:
                            blp_day_df.to_excel(writer, sheet_name='process data BLP day wise', index=False)
                            self.log_message("Added 'process data BLP day wise' sheet")
                            sheets_created += 1
                
                if sla_type == "DLP" or sla_type == "ALL":
                    if data_type == "Meter-wise" or data_type == "Day-wise":
                        # Create DLP meter wise sheet
                        dlp_meter_df = self.create_processed_data_dlp_meter_wise()
                        if dlp_meter_df is not None and not dlp_meter_df.empty:
                            dlp_meter_df.to_excel(writer, sheet_name='process data DLP meter wise', index=False)
                            self.log_message("Added 'process data DLP meter wise' sheet")
                            sheets_created += 1
                    
                    if data_type == "Day-wise":
                        # Create DLP day wise sheet
                        dlp_day_df = self.create_processed_data_dlp_day_wise()
                        if dlp_day_df is not None and not dlp_day_df.empty:
                            dlp_day_df.to_excel(writer, sheet_name='process data DLP day wise', index=False)
                            self.log_message("Added 'process data DLP day wise' sheet")
                            sheets_created += 1
            
            if sheets_created > 0:
                self.log_message(f"\nFinal_processed_data created successfully: {filename}")
                self.log_message(f"Total sheets created: {sheets_created}")
            else:
                self.log_message("No sheets were created for Final_processed_data")
                # Remove empty file
                if os.path.exists(filename):
                    os.remove(filename)
                    
        except Exception as e:
            self.log_message(f"Error creating Final_processed_data: {str(e)}")
    
    def run_process(self):
        """Main process to run based on selections"""
        if not self.vpn_connected and self.fetch_var.get() == "YES":
            self.log_message("VPN not connected. Please check VPN first.")
            return
        
        if self.fetch_var.get() == "NO":
            # Load all available data files
            self.load_all_data_files()
            # Create Final_processed_data
            self.create_final_processed_data()
            return
        
        # Filter data first (needed for both fetch and load operations)
        self.filter_data()
        
        if self.filtered_data is None or self.filtered_data.empty:
            self.log_message("No data to process after filtering.")
            return
        
        sla_type = self.sla_type_var.get()
        
        if self.fetch_var.get() == "YES":
            # Fetch new data
            self.log_message("Starting data fetch process...")
            
            if sla_type == "ALL":
                # Run both BLP and DLP queries
                for st in ["BLP", "DLP"]:
                    self.log_message(f"\nProcessing {st} data...")
                    query = self.get_query(st)
                    if query is None:
                        continue
                    
                    self.log_message(f"Executing {st} query...")
                    result_df = self.execute_query(query)
                    
                    if result_df is not None:
                        self.save_results(result_df, st)
            else:
                # Run single query for selected SLA type
                query = self.get_query(sla_type)
                if query is None:
                    return
                
                self.log_message("Executing query...")
                result_df = self.execute_query(query)
                
                if result_df is not None:
                    self.save_results(result_df, sla_type)
            
            # After fetching data, create Final_processed_data
            self.create_final_processed_data()
            
            
       
       
            
            
            
class AlarmReportApp:
    def __init__(self, root, go_back_callback):
        self.root = root
        self.go_back_callback = go_back_callback
        self.root.title("Alarm Report")
        self.root.geometry("1200x700")
        self.root.configure(bg='white')
        
        # Style configuration
        self.style = ttk.Style()
        self.style.configure('TFrame', background='MediumAquamarine')
        self.style.configure('TLabel', background='white', font=('Arial', 10))
        
        # Main frames
        self.button_frame = ttk.Frame(root, width=500, padding="10")
        self.button_frame.pack(side=tk.LEFT, fill=tk.Y, expand=False)
        
        self.log_frame = ttk.Frame(root, padding="10")
        self.log_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        
        # Log text widget
        self.log_text = tk.Text(self.log_frame, wrap=tk.WORD, width=80, height=30, 
                               font=('Consolas', 10), bg='black', fg='white')
        self.log_text.pack(fill=tk.BOTH, expand=True)
        
        # Scrollbar for log
        scrollbar = ttk.Scrollbar(self.log_frame, command=self.log_text.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.config(yscrollcommand=scrollbar.set)
        
        # Add widgets to button frame
        self.create_widgets()
        
        # Initialize variables
        self.excel_data = None
        self.vpn_connected = False
        
        # # Load previous data if exists
        # self.load_previous_data()
    
    def log_message(self, message):
        """Add message to log with timestamp"""
        timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.log_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.log_text.see(tk.END)
        self.root.update()
    
    def create_widgets(self):
        """Create all GUI widgets for Alarm Report"""
        # Go Back Button (top right)
        go_back_button = tk.Button(self.button_frame, text="← Go Back", 
                                 command=self.go_back_callback,
                                 bg='#f44336', fg='white',
                                 font=('Arial', 10, 'bold'),
                                 bd=0, padx=15, pady=5,
                                 activebackground='#d32f2f',
                                 activeforeground='white')
        go_back_button.grid(row=0, column=2, sticky=tk.E, pady=5)
        
        # Bind hover effects
        go_back_button.bind("<Enter>", lambda e: go_back_button.config(bg='#d32f2f'))
        go_back_button.bind("<Leave>", lambda e: go_back_button.config(bg='#f44336'))
        
        # Title
        title_label = ttk.Label(self.button_frame, text="Alarm Report", 
                              font=('Arial', 14, 'bold'))
        title_label.grid(row=1, column=0, columnspan=2, pady=10)
        
        # VPN Check Button
        vpn_button = tk.Button(self.button_frame, text="Check VPN Connection", 
                              command=self.check_vpn, 
                              bg='#2196F3', fg='white',
                              font=('Arial', 10, 'bold'),
                              bd=0, padx=20, pady=10,
                              activebackground='#42A5F5',
                              activeforeground='white')
        vpn_button.grid(row=2, column=0, columnspan=2, pady=5, sticky=tk.EW)
        
        # Bind hover effects
        vpn_button.bind("<Enter>", lambda e: vpn_button.config(bg='#42A5F5'))
        vpn_button.bind("<Leave>", lambda e: vpn_button.config(bg='#2196F3'))
        
        # Select File Button
        excel_button = tk.Button(self.button_frame, text="Select File", 
                               command=self.load_excel, 
                               bg='#2196F3', fg='white',
                               font=('Arial', 10, 'bold'),
                               bd=0, padx=20, pady=10,
                               activebackground='#42A5F5',
                               activeforeground='white')
        excel_button.grid(row=3, column=0, columnspan=2, pady=5, sticky=tk.EW)
        
        # Bind hover effects
        excel_button.bind("<Enter>", lambda e: excel_button.config(bg='#42A5F5'))
        excel_button.bind("<Leave>", lambda e: excel_button.config(bg='#2196F3'))
        
        # Alarm Type Dropdown
        self.alarm_type_var = tk.StringVar()
        alarm_type_label = ttk.Label(self.button_frame, text="Alarm Type:")
        alarm_type_label.grid(row=4, column=0, sticky=tk.W, pady=5)
        
        self.alarm_type_combo = ttk.Combobox(self.button_frame, textvariable=self.alarm_type_var, 
                                           values=["Last Gasp- Occurrence", "First Breath- Restoration", 
                                                  "Over Voltage", "Voltage unbalance"],
                                           state="readonly")
        self.alarm_type_combo.grid(row=4, column=1, columnspan=2, sticky=tk.EW, pady=5)
        self.alarm_type_combo.set("Last Gasp- Occurrence")
        
        # Server Time Selection
        server_time_label = ttk.Label(self.button_frame, text="Server Time:")
        server_time_label.grid(row=5, column=0, sticky=tk.W, pady=5)
        
        # Use DateEntry for calendar selection
        try:
            from tkcalendar import DateEntry
            self.server_time_entry = DateEntry(self.button_frame, width=12, background='darkblue',
                                             foreground='white', borderwidth=2, date_pattern='yyyy-mm-dd')
            self.server_time_entry.grid(row=5, column=1, columnspan=2, sticky=tk.EW, pady=5)
        except ImportError:
            # Fallback to regular Entry if tkcalendar is not available
            self.server_time_entry = ttk.Entry(self.button_frame, width=12)
            self.server_time_entry.grid(row=5, column=1, columnspan=2, sticky=tk.EW, pady=5)
            self.server_time_entry.insert(0, datetime.datetime.now().strftime("%Y-%m-%d"))
        
        # Run Process Button
        run_button = tk.Button(self.button_frame, text="Run Process", 
                             command=self.run_process, 
                             bg='#4CAF50', fg='white',
                             font=('Arial', 10, 'bold'),
                             bd=0, padx=20, pady=10,
                             activebackground='#66BB6A',
                             activeforeground='white')
        run_button.grid(row=6, column=0, columnspan=3, pady=20, sticky=tk.EW)
        
        # Bind hover effects
        run_button.bind("<Enter>", lambda e: run_button.config(bg='#66BB6A'))
        run_button.bind("<Leave>", lambda e: run_button.config(bg='#4CAF50'))
    
    def check_vpn(self):
        """Check VPN connection by testing database server connectivity"""
        self.log_message("Checking VPN connection...")
        
        host = "DB IP"
        port = 6412  # PostgreSQL port
        
        try:
            # Create a socket connection
            s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
            s.settimeout(5)  # 5-second timeout
            
            # Attempt connection
            s.connect((host, port))
            s.close()
            
            self.log_message("VPN connected successfully!")
            self.vpn_connected = True
            
        except socket.timeout:
            self.log_message("VPN connection timeout - server not responding")
            self.vpn_connected = False
            
        except ConnectionRefusedError:
            self.log_message("VPN connection refused - server may be down")
            self.vpn_connected = False
            
        except socket.gaierror:
            self.log_message("VPN hostname resolution failed - check DNS or VPN")
            self.vpn_connected = False
            
        except Exception as e:
            self.log_message(f"VPN check error: {str(e)}")
            self.vpn_connected = False
        
        
    
    def load_excel(self):
        """Load Excel file with meter_number column and save to local data_selve.dat"""
        file_path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=(("Excel files", "*.xlsx *.xls"), ("All files", "*.*"))
        )
        
        if file_path:
            try:
                self.log_message(f"Loading Excel file: {file_path}")
                self.excel_data = pd.read_excel(file_path)
                
                # Check if meter_number column exists
                if 'meter_number' not in self.excel_data.columns:
                    self.log_message("Error: 'meter_number' column not found in Excel file")
                    messagebox.showerror("Error", "'meter_number' column not found in Excel file")
                    return
                
                # Save to local file
                with open('data_selve.dat', 'wb') as f:
                    pickle.dump(self.excel_data, f)
                
                self.log_message(f"Total meter numbers loaded: {len(self.excel_data)}")
                
            except Exception as e:
                self.log_message(f"Error loading Excel file: {str(e)}")
                messagebox.showerror("Error", f"Failed to load Excel file: {str(e)}")
    
    def load_previous_data(self):
        """Load previously saved data if exists"""
        if os.path.exists('data_selve.dat'):
            try:
                with open('data_selve.dat', 'rb') as f:
                    self.excel_data = pickle.load(f)
                    self.log_message(f"Loaded previous data with {len(self.excel_data)} records")
            except Exception as e:
                self.log_message(f"Error loading previous data: {str(e)}")
    
    def get_meter_numbers_for_query(self):
        """Get meter numbers in list format for batch processing"""
        if self.excel_data is None:
            self.log_message("No data available. Please load Excel file first.")
            return []
        
        meter_numbers = self.excel_data['meter_number'].unique().tolist()
        return meter_numbers
    
    def connect_alarm_db(self):
        """Connect to alarm database using credentials"""
        Project = {
            'MSEDCL': {
                'IP': '1',
                'Port': '',
                'uid': 'DB USERNAME',
                'pwd': 'DB PASSWORD',
                'MTR': 'DB NAME OR SCHEMA NAME',
            }
        }
        
        Prj_in = 'MSEDCL'
        Module = 'MTR'
        
        DBIP = Project[Prj_in]['IP']
        DBPort = Project[Prj_in]['Port']
        DBUID = Project[Prj_in]['uid']
        DBPwd = Project[Prj_in]['pwd']
        BaseDB = Project[Prj_in][Module]
        
        try:
            # self.log_message("Connecting to alarm database...")
            conn = psycopg2.connect(
                host=DBIP, port=DBPort, database=BaseDB,
                user=DBUID, password=DBPwd
            )
            cur = conn.cursor()
            # self.log_message("Alarm database connected successfully!")
            return cur, conn
        except (Exception, psycopg2.DatabaseError) as error:
            self.log_message(f'Alarm DB Connection Failed. Error: {error}')
            return None, None
    
    def execute_alarm_query(self, query, meter_numbers_batch, batch_size=1000):
        """Execute alarm SQL query for a batch of meter numbers and return results"""
        cur, conn = self.connect_alarm_db()
        if cur is None:
            return None
        
        try:
            # Format meter numbers for the query
            meter_numbers_str = ", ".join([f"'{num}'" for num in meter_numbers_batch])
            batch_query = query.replace("meter_number in ()", f"meter_number in ({meter_numbers_str})")
            
            # First get total count of records for this batch
            count_query = f"SELECT COUNT(*) FROM ({batch_query}) as subquery"
            cur.execute(count_query)
            total_records = cur.fetchone()[0]
            
            if total_records == 0:
                self.log_message(f"Alarm Data Received for Lot {meter_numbers_batch[0]} : 0, Total Count : 0")
                return pd.DataFrame()
            
            # Check if we need batching
            if total_records <= batch_size:
                # Fetch all data at once
                cur.execute(batch_query)
                all_data = cur.fetchall()
                columns = [desc[0] for desc in cur.description]
            else:
                # Process in batches
                offset = 0
                all_data = []
                columns = None
                
                while offset < total_records:
                    batch_fetch_query = f"{batch_query} LIMIT {batch_size} OFFSET {offset}"
                    cur.execute(batch_fetch_query)
                    batch_data = cur.fetchall()
                    
                    # Get column names only once
                    if columns is None:
                        columns = [desc[0] for desc in cur.description]
                    
                    all_data.extend(batch_data)
                    offset += batch_size
            
            # Create DataFrame from all data
            df = pd.DataFrame(all_data, columns=columns)
            return df
            
        except (Exception, psycopg2.DatabaseError) as error:
            self.log_message(f'Alarm query execution failed for this batch. Error: {error}')
            return None
        finally:
            cur.close()
            conn.close()
    
    def get_alarm_query(self):
        """Get the alarm query template based on selections"""
        if self.excel_data is None:
            self.log_message("No Excel data loaded. Please select a file first.")
            return None
        
        alarm_type = self.alarm_type_var.get()
        try:
            server_time = self.server_time_entry.get()
        except:
            server_time = datetime.datetime.now().strftime("%Y-%m-%d")
        
        # Create a query template with a placeholder for meter numbers
        query = f"""
        select meter_number, alarm_active, count(*) as alarmCount 
        from meter_data.meter_alarm 
        where alarm_active in ('{alarm_type}')
        and ABS(EXTRACT(EPOCH FROM (server_time - alarm_time))) < 180
        and alarm_time < server_time
        and server_time >= '{server_time}'
        and meter_number in ()
        group by meter_number, alarm_active
        order by meter_number desc
        """
        
        return query
    
    def save_alarm_results(self, df):
        """Save alarm results to Excel file and locally"""
        if df is None or df.empty:
            self.log_message("No alarm data to save.")
            return
        
        # Save to data_selve.dat first
        try:
            with open('data_selve.dat', 'wb') as f:
                pickle.dump(df, f)
            # self.log_message("Alarm data saved locally to data_selve.dat")
        except Exception as e:
            self.log_message(f"Error saving alarm data locally: {str(e)}")
        
        # Save to Excel file
        filename = f"Final_alarm_report_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        
        try:
            # Check if data exceeds Excel row limit
            if len(df) > 1048576:
                # Save as CSV
                csv_filename = f"Final_alarm_report_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
                df.to_csv(csv_filename, index=False)
                self.log_message(f"Data too large for Excel ({len(df)} rows). Alarm results saved to CSV: {csv_filename}")
            else:
                # Save as Excel
                df.to_excel(filename, index=False)
                self.log_message(f"Alarm results saved to Excel: {filename}")
                
        except Exception as e:
            self.log_message(f"Error saving alarm results: {str(e)}")
    
    def run_process(self):
        """Main process to run alarm report"""
        if not self.vpn_connected:
            self.log_message("VPN not connected. Please check VPN first.")
            return
        
        if self.excel_data is None:
            self.log_message("No Excel data loaded. Please select a file first.")
            return
        
        self.log_message("Starting alarm report process...")
        
        # Get the query template
        query_template = self.get_alarm_query()
        if query_template is None:
            return
        
        # Get meter numbers as a list
        meter_numbers = self.get_meter_numbers_for_query()
        if not meter_numbers:
            self.log_message("No meter numbers found in the Excel file.")
            return
        
        # Process meter numbers in batches to avoid memory issues
        batch_size = 1000 
        total_meters = len(meter_numbers)
        all_results = []
        
        self.log_message(f"Processing {total_meters} meter numbers in batches of {batch_size}")
        
        for i in range(0, total_meters, batch_size):
            batch_start = i
            batch_end = min(i + batch_size, total_meters)
            batch_numbers = meter_numbers[batch_start:batch_end]
            lot_number = i // batch_size + 1
            
            # Execute query for this batch
            batch_result = self.execute_alarm_query(query_template, batch_numbers)
            
            if batch_result is not None and not batch_result.empty:
                all_results.append(batch_result)
                # Show simplified progress message
                self.log_message(f"Alarm Data Received for Lot {lot_number} : {len(batch_numbers)}, Total Count : {len(batch_result)}")
            else:
                self.log_message(f"Alarm Data Received for Lot {lot_number} : {len(batch_numbers)}, Total Count : 0")
            
            # Update overall progress
            progress = min(batch_end, total_meters)
            self.log_message(f"Overall progress: {progress}/{total_meters} meter numbers processed ({progress/total_meters:.1%})")
        
        # Combine all batch results
        if all_results:
            final_result = pd.concat(all_results, ignore_index=True)
            self.log_message(f"\nAlarm report completed successfully. Total records: {len(final_result)}")
            self.save_alarm_results(final_result)
        else:
            self.log_message("\nNo alarm data found for any meter numbers")
if __name__ == "__main__":
    root = tk.Tk()
    app = MainApplication(root)
    root.mainloop()