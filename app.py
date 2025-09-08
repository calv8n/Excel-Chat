import streamlit as st
import pandas as pd
import numpy as np
from typing import Dict, Any
import os
import locale
import re

# Import custom modules
from config import Config
from utils.excel_handler import ExcelHandler
from utils.llm_handler import LLMHandler
from utils.plot_generator import PlotGenerator
from utils.sql_handler import SimpleSQLHandler

# Page configuration
st.set_page_config(
    page_title=Config.PAGE_TITLE,
    page_icon=Config.PAGE_ICON,
    layout=Config.LAYOUT,
    initial_sidebar_state="expanded",
)


class ChatToExcelApp:
    """Main application class for Chat to Excel"""

    def __init__(self):
        self.excel_handler = ExcelHandler()
        self.llm_handler = LLMHandler()
        self.plot_generator = PlotGenerator()
        self.sql_handler = SimpleSQLHandler()

        # Initialize session state
        self._initialize_session_state()

        # Restore data if it exists in session state
        self._restore_data_from_session_state()

    def _format_inr(self, amount):
        """Format amount as Indian Rupees with proper separators"""
        try:
            if pd.isna(amount) or amount == 0:
                return "₹0"

            # Convert to absolute value for formatting
            abs_amount = abs(float(amount))

            # Format with Indian number system (lakhs, crores)
            if abs_amount >= 10000000:  # 1 crore
                formatted = f"₹{abs_amount/10000000:.2f} Cr"
            elif abs_amount >= 100000:  # 1 lakh
                formatted = f"₹{abs_amount/100000:.2f} L"
            elif abs_amount >= 1000:  # Thousands
                formatted = f"₹{abs_amount/1000:.1f}K"
            else:
                formatted = f"₹{abs_amount:,.0f}"

            # Add negative sign if original amount was negative
            if float(amount) < 0:
                formatted = "-" + formatted

            return formatted
        except (ValueError, TypeError):
            return "₹0"

    def _format_inr_full(self, amount):
        """Format amount as full INR with commas"""
        try:
            if pd.isna(amount) or amount == 0:
                return "₹0"

            # Use Indian number formatting
            formatted_amount = f"₹{abs(float(amount)):,.0f}"

            # Add negative sign if needed
            if float(amount) < 0:
                formatted_amount = "-" + formatted_amount

            return formatted_amount
        except (ValueError, TypeError):
            return "₹0"

    def _format_dataframe_for_display(self, df):
        """Format DataFrame with proper INR formatting for display"""
        try:
            display_df = df.copy()

            # Define INR amount columns that need formatting
            inr_columns = [
                "Total Purchase Value  July 25 against the Vendors (INR)",
                "Product of \n(Total Purchase  Value x Old Payment Terms) -INR",
                "Product of \n(Total Purchase Value  x Target (New) Payment Terms) INR",
                "Accounts Payable per Day",
                "Improvement in Cash Inventory (CF) on Improvement  of WAPT",
                "Interest Income foregone on Cash Inventory (CF) @ 5.15% P.A",
            ]

            # Format INR columns
            for col in inr_columns:
                if col in display_df.columns:
                    # Create formatted version for display
                    display_df[f"{col} (Formatted)"] = display_df[col].apply(
                        self._format_inr_full
                    )

            return display_df

        except Exception as e:
            st.error(f"Error formatting DataFrame: {str(e)}")
            return df

    def _initialize_session_state(self):
        """Initialize Streamlit session state variables"""
        if "data_loaded" not in st.session_state:
            st.session_state.data_loaded = False
        if "chat_history" not in st.session_state:
            st.session_state.chat_history = []
        if "excel_data" not in st.session_state:
            st.session_state.excel_data = None
        if "excel_filename" not in st.session_state:
            st.session_state.excel_filename = None
        if "excel_columns" not in st.session_state:
            st.session_state.excel_columns = []
        if "show_plot_interface" not in st.session_state:
            st.session_state.show_plot_interface = False
        if "plot_suggestion" not in st.session_state:
            st.session_state.plot_suggestion = None
        if "current_plot" not in st.session_state:
            st.session_state.current_plot = None
        if "show_payment_optimization" not in st.session_state:
            st.session_state.show_payment_optimization = False
        if "optimization_result" not in st.session_state:
            st.session_state.optimization_result = None
        if "editable_result" not in st.session_state:
            st.session_state.editable_result = None
        if "show_editor" not in st.session_state:
            st.session_state.show_editor = False

    def _restore_data_from_session_state(self):
        """Restore data from session state if it exists"""
        if st.session_state.data_loaded and st.session_state.excel_data is not None:
            # Restore Excel handler data
            self.excel_handler.data = st.session_state.excel_data
            self.excel_handler.filename = st.session_state.excel_filename
            self.excel_handler.columns = st.session_state.excel_columns

            # Restore LLM context
            excel_context = self.excel_handler.get_context_for_llm()
            self.llm_handler.set_excel_context(excel_context)

            # Restore SQL handler data (without showing debug messages again)
            try:
                self.sql_handler.df = st.session_state.excel_data
                import sqlite3

                self.sql_handler.connection = sqlite3.connect(":memory:")
                st.session_state.excel_data.to_sql(
                    self.sql_handler.table_name,
                    self.sql_handler.connection,
                    index=False,
                    if_exists="replace",
                )
            except Exception as e:
                st.error(f"Error restoring SQL data: {str(e)}")

    def run(self):
        """Main application entry point"""
        try:
            # Validate configuration
            Config.validate_config()

            # Display header
            self._display_header()

            # Main application logic
            if not st.session_state.data_loaded:
                self._display_upload_section()
            else:
                self._display_main_interface()

        except Exception as e:
            st.error(f"Application error: {str(e)}")
            st.info("Please check your configuration and try again.")

    def _display_header(self):
        """Display application header"""
        st.title("📊 Chat to Excel")
        st.markdown("---")

        col1, col2, col3 = st.columns([2, 1, 1])
        with col1:
            st.markdown(
                "**Upload your accounting/financial Excel file and start analyzing your data!**"
            )
        with col2:
            if st.session_state.data_loaded:
                if st.button("🗑️ Clear Data"):
                    self._reset_application()
        with col3:
            if st.session_state.data_loaded:
                if st.button("💬 Clear Chat"):
                    st.session_state.chat_history = []
                    self.llm_handler.clear_conversation()
                    st.rerun()

    def _display_upload_section(self):
        """Display file upload interface"""
        st.header("📁 Upload Excel File")

        # File uploader
        uploaded_file = st.file_uploader(
            "Choose an Excel file",
            type=["xlsx", "xls"],
            help=f"Maximum file size: {Config.MAX_FILE_SIZE_MB}MB",
        )

        if uploaded_file is not None:
            with st.spinner("Processing your Excel file..."):
                if self.excel_handler.upload_and_process_file(uploaded_file):
                    # Store data in session state for persistence
                    st.session_state.excel_data = self.excel_handler.data
                    st.session_state.excel_filename = self.excel_handler.filename
                    st.session_state.excel_columns = self.excel_handler.columns

                    # Set Excel context for LLM
                    excel_context = self.excel_handler.get_context_for_llm()
                    self.llm_handler.set_excel_context(excel_context)

                    # Load data into SQL handler
                    self.sql_handler.load_data(self.excel_handler.data)

                    st.session_state.data_loaded = True
                    st.rerun()

        # Display sample data format
        self._display_sample_format()

    def _display_sample_format(self):
        """Display expected Excel format"""
        st.markdown("### 📋 Expected Excel Format")
        st.info(
            """
        For best results, your accounting/financial Excel file should contain:
        - **Headers in the first row**
        - **Amount in Local Currency** (for financial analysis)
        - **Vendor Name and Account** columns
        - **Date columns** (Document Date, Posting Date, Net Due Date)
        - **Clean data** without merged cells
        """
        )

    def _display_main_interface(self):
        """Display main application interface after data is loaded"""
        # Sidebar
        self._display_sidebar()

        # Check if payment optimization is active
        if st.session_state.show_payment_optimization:
            self._display_payment_optimization_interface()
        else:
            # Main content area
            col1, col2 = st.columns([2, 1])

            with col1:
                self._display_chat_interface()

            with col2:
                self._display_data_info()

    def _display_sidebar(self):
        """Display sidebar with data information and controls"""
        with st.sidebar:
            st.header("📊 Data Overview")

            # Basic data info
            data_info = self.excel_handler.get_data_info()
            st.metric("Total Rows", data_info.get("shape", (0, 0))[0])
            st.metric("Total Columns", data_info.get("shape", (0, 0))[1])

            # Show INR formatting notice
            if self.excel_handler.data is not None:
                amount_columns = [
                    col
                    for col in self.excel_handler.columns
                    if any(
                        word in str(col).lower()
                        for word in ["amount", "value", "inr", "rupee", "currency"]
                    )
                ]
                if amount_columns:
                    st.success("💰 INR formatting active")

            # Display columns
            st.subheader("📋 Available Columns")
            for col in self.excel_handler.columns:
                st.write(f"• {col}")

            st.markdown("---")

            # Quick actions
            st.subheader("⚡ Quick Actions")

            if st.button("📈 Show Statistics"):
                self._display_statistics()

            if st.button("🔍 Data Quality Check"):
                self._run_data_quality_check()

            if st.button("📊 Generate Plots"):
                self._show_plot_generator()

            # Plot generation interface
            if st.session_state.show_plot_interface:
                self._display_plot_interface()

            st.markdown("---")

            # Payment Optimization section
            st.subheader("💰 Payment Optimization")
            if st.button("🔧 Optimize Payment Terms"):
                self._show_payment_optimization()

    def _display_plot_interface(self):
        """Display plot generation interface in sidebar"""
        st.markdown("---")
        st.subheader("🎨 Plot Generator")

        if st.session_state.plot_suggestion:
            # Show plot suggestion
            st.write("**AI Suggestion:**")
            with st.expander("💡 View Suggestion", expanded=False):
                st.write(st.session_state.plot_suggestion.get("suggestion", ""))

            # Plot configuration
            st.write("**Create Your Plot:**")

            plot_type = st.selectbox(
                "Plot Type:",
                options=self.plot_generator.supported_plot_types,
                key="sidebar_plot_type_selector",
            )

            x_column = st.selectbox(
                "X-axis:",
                options=self.excel_handler.columns,
                key="sidebar_x_axis_selector",
            )

            # Additional options based on plot type
            y_column = None
            if plot_type not in ["histogram", "pie"]:
                y_column = st.selectbox(
                    "Y-axis:",
                    options=[None] + self.excel_handler.columns,
                    key="sidebar_y_axis_selector",
                )

            col1, col2 = st.columns(2)
            with col1:
                if st.button("🎨 Create Plot", key="sidebar_create_plot_btn"):
                    self._create_and_display_plot(plot_type, x_column, y_column)

            with col2:
                if st.button("❌ Close", key="close_plot_interface"):
                    st.session_state.show_plot_interface = False
                    st.session_state.plot_suggestion = None
                    st.rerun()

    def _display_chat_interface(self):
        """Display chat interface"""
        st.header("💬 Chat with Your Data")

        # Display chat history
        for message in st.session_state.chat_history:
            with st.chat_message(message["role"]):
                st.write(message["content"])

        # Chat input
        if prompt := st.chat_input("Ask a question about your Excel data..."):
            # Add user message to chat history
            st.session_state.chat_history.append({"role": "user", "content": prompt})

            with st.chat_message("user"):
                st.write(prompt)

            # Generate response
            with st.chat_message("assistant"):
                with st.spinner("Thinking..."):
                    # Check if it's a plot request
                    if any(
                        word in prompt.lower()
                        for word in ["plot", "chart", "graph", "visualize", "show"]
                    ):
                        self._handle_plot_request(prompt)
                    # Check if it's an analytical query that needs SQL
                    elif self.sql_handler.is_analytical_query(prompt):
                        self._handle_analytical_query(prompt)
                    else:
                        response = self.llm_handler.generate_chat_response(prompt)
                        st.write(response)
                        st.session_state.chat_history.append(
                            {"role": "assistant", "content": response}
                        )

    def _display_data_info(self):
        """Display data preview and information"""
        # Plot display area
        if st.session_state.current_plot:
            st.header("📊 Current Visualization")

            plot_data = st.session_state.current_plot
            fig = plot_data["figure"]
            config = plot_data["config"]

            # Display plot
            st.plotly_chart(fig, use_container_width=True)

            # Plot info and controls
            col1, col2, col3 = st.columns(3)
            with col1:
                st.info(f"**Type:** {config['type'].title()}")
            with col2:
                st.info(f"**Created:** {plot_data['created_at']}")
            with col3:
                if st.button("📄 Export HTML", key="export_current_plot"):
                    filepath = self.plot_generator.export_plot_as_html(fig)
                    st.success(f"Saved: {filepath}")

            if st.button("❌ Clear Plot", key="clear_current_plot"):
                st.session_state.current_plot = None
                st.rerun()

            st.markdown("---")

        st.header("📋 Data Preview")

        # Data preview with INR formatting
        preview_data = self.excel_handler.get_data_preview()

        # Format amount columns for display
        if not preview_data.empty:
            display_data = preview_data.copy()

            # Find amount/currency columns and format them
            amount_columns = []
            for col in display_data.columns:
                col_lower = str(col).lower()
                if any(
                    word in col_lower
                    for word in ["amount", "value", "inr", "rupee", "currency"]
                ):
                    amount_columns.append(col)

            # Format amount columns
            for col in amount_columns:
                if display_data[col].dtype in ["float64", "int64", "float32", "int32"]:
                    display_data[f"{col} (Formatted)"] = display_data[col].apply(
                        self._format_inr_full
                    )

            st.dataframe(display_data, use_container_width=True)

            if amount_columns:
                st.caption(
                    f"💰 Currency columns formatted in INR: {', '.join(amount_columns)}"
                )
        else:
            st.dataframe(preview_data, use_container_width=True)

        # Statistics with INR formatting
        if st.expander("📊 Basic Statistics"):
            stats = self.excel_handler.get_statistics()

            if not stats.empty:
                # Create formatted version for amount columns
                display_stats = stats.copy()

                # Find amount columns in statistics
                amount_cols_in_stats = []
                for col in display_stats.columns:
                    col_lower = str(col).lower()
                    if any(
                        word in col_lower
                        for word in ["amount", "value", "inr", "rupee", "currency"]
                    ):
                        amount_cols_in_stats.append(col)

                # Add formatted versions
                for col in amount_cols_in_stats:
                    formatted_col = f"{col} (₹)"
                    for stat_row in display_stats.index:
                        original_value = display_stats.loc[stat_row, col]
                        if pd.notna(original_value):
                            display_stats.loc[stat_row, formatted_col] = (
                                self._format_inr(original_value)
                            )
                        else:
                            display_stats.loc[stat_row, formatted_col] = "₹0"

                st.dataframe(display_stats)

                if amount_cols_in_stats:
                    st.caption(
                        "💰 Amount statistics shown in both raw numbers and formatted INR"
                    )
            else:
                st.dataframe(stats)

    def _handle_plot_request(self, user_request: str):
        """Handle user request for creating plots"""
        try:
            # Get plot suggestion from LLM
            data_context = self.excel_handler.get_context_for_llm()
            plot_suggestion = self.llm_handler.generate_plot_suggestion(
                user_request, data_context
            )

            if plot_suggestion.get("success"):
                # Store plot suggestion in session state and show interface
                st.session_state.plot_suggestion = plot_suggestion
                st.session_state.show_plot_interface = True

                st.write("🎨 **Plot Request Received!**")
                st.write(
                    "Plot suggestion generated. Please check the **Plot Generator** section in the sidebar to create your visualization."
                )
                st.info(
                    "👆 The plot creation interface is now available in the sidebar to keep your chat history intact."
                )

                # Add to conversation history
                response = f"Plot request received: {user_request}\n\nPlot interface activated in sidebar."
                st.session_state.chat_history.append(
                    {"role": "assistant", "content": response}
                )

            else:
                error_msg = plot_suggestion.get(
                    "error", "Error generating plot suggestion"
                )
                st.error(error_msg)
                st.session_state.chat_history.append(
                    {"role": "assistant", "content": error_msg}
                )

        except Exception as e:
            error_msg = f"Error handling plot request: {str(e)}"
            st.error(error_msg)
            st.session_state.chat_history.append(
                {"role": "assistant", "content": error_msg}
            )

    def _handle_analytical_query(self, user_query: str):
        """Handle analytical queries using SQL"""
        try:
            # Generate SQL query
            sql_prompt = self.sql_handler.generate_sql_prompt(user_query)
            sql_query = self.llm_handler.generate_sql_query(sql_prompt)

            # Show generated SQL (optional - can be removed)
            with st.expander("🔍 Generated SQL Query", expanded=False):
                st.code(sql_query, language="sql")

            # Execute SQL query
            results_df = self.sql_handler.execute_sql_query(sql_query)

            if results_df is not None and not results_df.empty:
                # Format results for LLM interpretation
                results_text = self.sql_handler.format_results_for_llm(
                    results_df, user_query
                )

                # Get LLM interpretation
                interpretation = self.llm_handler.interpret_sql_results(results_text)

                st.write(interpretation)

                # Show data table
                with st.expander("📊 Query Results", expanded=False):
                    st.dataframe(results_df, use_container_width=True)

                # Add to conversation history
                full_response = f"{interpretation}\n\n[SQL Query executed successfully]"
                st.session_state.chat_history.append(
                    {"role": "assistant", "content": full_response}
                )
            else:
                st.write("No results found for your query.")
                st.session_state.chat_history.append(
                    {"role": "assistant", "content": "No results found for your query."}
                )

        except Exception as e:
            st.error(f"Error processing analytical query: {str(e)}")
            # Fall back to regular chat
            response = self.llm_handler.generate_chat_response(user_query)
            st.write(response)
            st.session_state.chat_history.append(
                {"role": "assistant", "content": response}
            )

    def _create_and_display_plot(
        self, plot_type: str, x_column: str, y_column: str = None
    ):
        """Create and display plot"""
        try:
            # Prepare plot configuration
            plot_config = {
                "type": plot_type,
                "x": x_column,
                "y": y_column,
                "title": f"{plot_type.title()} Plot: {x_column}"
                + (f" vs {y_column}" if y_column else ""),
            }

            # Create plot
            fig = self.plot_generator.create_plot(self.excel_handler.data, plot_config)

            if fig:
                # Store plot in session state
                st.session_state.current_plot = {
                    "figure": fig,
                    "config": plot_config,
                    "created_at": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S"),
                }

                # Close the plot interface
                st.session_state.show_plot_interface = False
                st.session_state.plot_suggestion = None

                # Add to chat history
                plot_description = f"Created {plot_type} plot: {x_column}" + (
                    f" vs {y_column}" if y_column else ""
                )
                st.session_state.chat_history.append(
                    {
                        "role": "assistant",
                        "content": f"✅ {plot_description}\n\nPlot is now displayed in the visualization area.",
                    }
                )

                st.success(
                    f"✅ Plot created successfully! Check the visualization area."
                )
                st.rerun()
            else:
                st.error(
                    "Failed to create plot. Please check your data and column selection."
                )

        except Exception as e:
            st.error(f"Error creating plot: {str(e)}")

    def _display_statistics(self):
        """Display statistical analysis"""
        stats = self.excel_handler.get_statistics()
        st.subheader("📊 Statistical Summary")
        st.dataframe(stats)

    def _run_data_quality_check(self):
        """Run data quality analysis"""
        data_info = self.excel_handler.get_data_info()

        st.subheader("🔍 Data Quality Report")

        # Missing values
        missing_values = data_info.get("missing_values", {})
        if any(count > 0 for count in missing_values.values()):
            st.warning("Missing Values Detected:")
            for col, count in missing_values.items():
                if count > 0:
                    st.write(f"• {col}: {count} missing values")
        else:
            st.success("No missing values found!")

        # Data types
        st.info("Column Data Types:")
        for col, dtype in data_info.get("dtypes", {}).items():
            st.write(f"• {col}: {dtype}")

    def _generate_business_insights(self):
        """Generate business insights using LLM"""
        try:
            data_context = self.excel_handler.get_context_for_llm()

            # You would implement this method in LLMHandler
            st.subheader("💡 Business Insights")
            st.info("Business insights feature coming soon!")

        except Exception as e:
            st.error(f"Error generating insights: {str(e)}")

    def _show_plot_generator(self):
        """Show simple plot generation interface"""
        st.session_state.show_plot_interface = True
        st.session_state.plot_suggestion = {
            "success": True,
            "suggestion": "Plot generator activated! Configure your visualization in the sidebar.",
        }
        st.rerun()

    def _show_payment_optimization(self):
        """Show payment optimization interface"""
        st.session_state.show_payment_optimization = True
        st.rerun()

    def _display_payment_optimization_interface(self):
        """Display payment optimization interface"""
        st.header("💰 Payment Terms Optimization")

        # Back button
        col1, col2, col3 = st.columns([1, 2, 1])
        with col1:
            if st.button("← Back to Chat"):
                st.session_state.show_payment_optimization = False
                st.rerun()

        with col2:
            st.markdown(
                "**Optimize payment terms to maximize cash inventory improvement**"
            )

        st.markdown("---")

        # Input section
        st.subheader("📊 Configuration")

        col1, col2 = st.columns(2)
        with col1:
            target_avg = st.number_input(
                "Target Average Payment Term (days):",
                min_value=30.0,
                max_value=60.0,
                value=44.0,
                step=0.1,
                help="The desired average of all target payment terms",
            )

        with col2:
            st.info(
                f"**Current Range:** 30-60 days\n**Your Target:** {target_avg} days"
            )

        # Optimization button
        if st.button("🚀 Run Optimization", key="run_optimization"):
            with st.spinner("Running payment term optimization..."):
                result = self._run_payment_optimization(target_avg)
                if result is not None and not result.empty:
                    st.session_state.optimization_result = result
                    st.success("✅ Optimization completed!")
                else:
                    st.error("❌ Optimization failed or returned empty results")

        # Display results
        if st.session_state.optimization_result is not None:
            try:
                self._display_optimization_results()
            except Exception as display_error:
                st.error(f"Error displaying results: {str(display_error)}")
                st.write(
                    "Debug: Optimization result type:",
                    type(st.session_state.optimization_result),
                )
                st.write(
                    "Debug: Optimization result shape:",
                    getattr(
                        st.session_state.optimization_result,
                        "shape",
                        "No shape attribute",
                    ),
                )

    def _run_payment_optimization(self, target_avg: float):
        """Run the payment optimization algorithm"""
        try:
            import numpy as np
            import re

            # Get the data
            data = self.excel_handler.data

            # Check for specific required columns
            payment_desc_col = "Pmt DescriptionDis"
            vendor_col = "Vendor Name"
            amount_col = "Amount in Local Currency"

            missing_cols = []
            if payment_desc_col not in data.columns:
                missing_cols.append(payment_desc_col)
            if vendor_col not in data.columns:
                missing_cols.append(vendor_col)
            if amount_col not in data.columns:
                missing_cols.append(amount_col)

            if missing_cols:
                st.error("❌ Required columns not found:")
                for col in missing_cols:
                    st.write(f"- Missing: **{col}**")
                st.write(f"Available columns: {list(data.columns)}")
                return None

            # Function to extract payment terms from text
            def extract_payment_terms(desc_text):
                """Extract payment terms from description text"""
                if pd.isna(desc_text):
                    return None

                # Look for patterns like "30 days", "21 Days", "within 30 days", etc.
                patterns = [
                    r"within\s+(\d+)\s+days",
                    r"(\d+)\s+days",
                    r"(\d+)\s+Days",
                    r"Payment\s+within\s+(\d+)",
                    r"(\d+)\s*day",
                ]

                text = str(desc_text).lower()
                for pattern in patterns:
                    match = re.search(pattern, text)
                    if match:
                        days = int(match.group(1))
                        # Map to valid terms, closest match
                        valid_terms = [0, 7, 15, 21, 30]
                        return min(valid_terms, key=lambda x: abs(x - days))

                return None

            # Extract payment terms from descriptions
            data_copy = data.copy()
            data_copy["extracted_payment_terms"] = data_copy[payment_desc_col].apply(
                extract_payment_terms
            )

            # Filter out rows where we couldn't extract payment terms
            data_filtered = data_copy[
                data_copy["extracted_payment_terms"].notna()
            ].copy()

            if data_filtered.empty:
                st.error(
                    "❌ Could not extract payment terms from the description column."
                )
                st.write("Sample descriptions found:")
                sample_descriptions = data[payment_desc_col].dropna().head(5)
                for desc in sample_descriptions:
                    st.write(f"- {desc}")
                return None

            # Group data by extracted payment terms
            valid_terms = [0, 7, 15, 21, 30]

            try:
                grouped = (
                    data_filtered.groupby("extracted_payment_terms")
                    .agg(
                        {
                            vendor_col: "count",  # Count vendors (transactions)
                            amount_col: "sum",  # Sum amounts
                        }
                    )
                    .reset_index()
                )

                # Rename columns for clarity
                grouped = grouped.rename(
                    columns={
                        "extracted_payment_terms": "current_payment_terms",
                        vendor_col: "vendor_count",
                        amount_col: "total_amount",
                    }
                )

            except Exception as group_error:
                st.error(f"Error during grouping: {str(group_error)}")
                return None

            # Ensure all payment terms are present (even if zero)
            for term in valid_terms:
                if term not in grouped["current_payment_terms"].values:
                    new_row = pd.DataFrame(
                        {
                            "current_payment_terms": [term],
                            "vendor_count": [0],
                            "total_amount": [0.0],
                        }
                    )
                    grouped = pd.concat([grouped, new_row], ignore_index=True)

            grouped = grouped.sort_values("current_payment_terms").reset_index(
                drop=True
            )

            st.info(
                f"📊 Extracted payment terms from {len(data_filtered)} transactions"
            )
            st.write("Payment terms distribution:")
            for _, row in grouped.iterrows():
                st.write(
                    f"- {int(row['current_payment_terms'])} days: {int(row['vendor_count'])} transactions, {self._format_inr_full(abs(row['total_amount']))}"
                )

            # Apply the optimization algorithm from test.py
            current_terms = grouped["current_payment_terms"].to_numpy(float)
            vendors = grouped["vendor_count"].to_numpy(float)
            amounts = np.abs(
                grouped["total_amount"].to_numpy(float)
            )  # Use absolute values

            # Algorithm parameters
            try:
                U = 60.0  # Upper limit
                L = 30.0  # Lower limit
                K = target_avg * vendors.sum()  # Target constraint

                # Calculate priority ratios
                ratio = amounts / np.maximum(vendors, 1)  # Avoid division by zero
                order = np.argsort(-ratio)

                # Initialize with minimum values
                x = np.full(len(grouped), L)
                need = K - (vendors * x).sum()

                # Distribute additional payment days based on priority
                for i in order:
                    if (
                        vendors[i] > 0 and need > 1e-9
                    ):  # Only consider groups with vendors and remaining need
                        cap = (U - x[i]) * vendors[i]
                        take = min(cap, need)
                        if take > 0:
                            x[i] += take / vendors[i]
                            need -= take
                        if need <= 1e-9:
                            break

            except Exception as algo_error:
                st.error(f"Error in optimization algorithm: {str(algo_error)}")
                return None

            # Create the optimized DataFrame with clean integer index
            result_df = pd.DataFrame(
                {
                    "Vendors": vendors.astype(int),
                    "Current Payment Terms": current_terms.astype(int),
                    "Target Payment Term": np.round(x, 2),
                    "Total Purchase Value  July 25 against the Vendors (INR)": amounts,
                }
            ).reset_index(drop=True)

            # Calculate additional columns
            try:
                result_df[
                    "Product of \n(Total Purchase  Value x Old Payment Terms) -INR"
                ] = (
                    result_df["Current Payment Terms"]
                    * result_df[
                        "Total Purchase Value  July 25 against the Vendors (INR)"
                    ]
                )

                result_df[
                    "Product of \n(Total Purchase Value  x Target (New) Payment Terms) INR"
                ] = (
                    result_df["Target Payment Term"]
                    * result_df[
                        "Total Purchase Value  July 25 against the Vendors (INR)"
                    ]
                )

                result_df["WAPT Present "] = result_df["Current Payment Terms"]
                result_df["WAPT Target"] = result_df["Target Payment Term"]
                result_df["Change - WAPT "] = (
                    result_df["WAPT Target"] - result_df["WAPT Present "]
                )
                result_df["Accounts Payable per Day"] = (
                    result_df["Total Purchase Value  July 25 against the Vendors (INR)"]
                    / 30
                )
                result_df[
                    "Improvement in Cash Inventory (CF) on Improvement  of WAPT"
                ] = (
                    result_df["Change - WAPT "] * result_df["Accounts Payable per Day"]
                )
                result_df[
                    "Interest Income foregone on Cash Inventory (CF) @ 5.15% P.A"
                ] = (
                    result_df[
                        "Improvement in Cash Inventory (CF) on Improvement  of WAPT"
                    ]
                    * 0.0515
                )

            except Exception as calc_error:
                st.error(f"Error calculating additional columns: {str(calc_error)}")
                return None

            return result_df

        except Exception as e:
            st.error(f"Error running optimization: {str(e)}")
            return None

    def render_llm_output(self, text: str):
        """
        Render LLM output with mixed normal text and LaTeX formulas.
        LaTeX parts must be enclosed in [ ... ].
        """
        parts = re.split(r"(\[.*?\])", text)

        for part in parts:
            part = part.strip()
            if not part:
                continue

            if part.startswith("[") and part.endswith("]"):
                # Remove brackets and render as LaTeX
                formula = part[1:-1].strip()
                print(formula)
                st.latex(formula)
            else:
                st.markdown(part)

    def _display_optimization_results(self):
        """Display optimization results and download option"""
        st.subheader("📊 Optimization Results")

        result_df = st.session_state.optimization_result

        # AI-Generated Financial Explanation
        with st.expander("🤖 AI Financial Analysis & Methodology", expanded=False):
            with st.spinner("Generating financial analysis..."):
                # Prepare optimization data for AI explanation
                optimization_summary = self._prepare_optimization_data_for_ai(result_df)
                ai_explanation = self.llm_handler.generate_optimization_explanation(
                    optimization_summary
                )
                self.render_llm_output(ai_explanation)

        st.markdown("---")

        # Display summary metrics
        col1, col2, col3, col4 = st.columns(4)

        with col1:
            actual_avg = (
                result_df["Target Payment Term"] * result_df["Vendors"]
            ).sum() / result_df["Vendors"].sum()
            st.metric("Achieved Average", f"{actual_avg:.2f} days")

        with col2:
            total_improvement = result_df[
                "Improvement in Cash Inventory (CF) on Improvement  of WAPT"
            ].sum()
            st.metric("Total CF Improvement", self._format_inr_full(total_improvement))

        with col3:
            total_interest = result_df[
                "Interest Income foregone on Cash Inventory (CF) @ 5.15% P.A"
            ].sum()
            st.metric("Annual Interest Income", self._format_inr_full(total_interest))

        with col4:
            max_change = result_df["Change - WAPT "].max()
            st.metric("Max Term Increase", f"{max_change:.1f} days")

        # Display options
        st.subheader("📋 Results Display")

        col1, col2 = st.columns(2)
        with col1:
            view_mode = st.radio(
                "Choose view mode:",
                ["📊 View Only", "✏️ Interactive Editor"],
                key="view_mode_selector",
            )

        with col2:
            if st.button("🔄 Reset to Original", key="reset_to_original"):
                # Ensure clean data with proper indexing
                clean_df = result_df.copy().reset_index(drop=True)
                st.session_state.editable_result = clean_df
                st.success("✅ Reset to original values")
                st.rerun()

        # Initialize editable result if needed
        if st.session_state.editable_result is None:
            clean_df = result_df.copy().reset_index(drop=True)
            st.session_state.editable_result = clean_df

        if view_mode == "✏️ Interactive Editor":
            self._display_interactive_editor()
        else:
            # Display read-only table
            try:
                # Clean and format the DataFrame for display
                display_df = result_df.copy()

                # Ensure all numeric columns are properly typed
                numeric_columns = [
                    "Vendors",
                    "Current Payment Terms",
                    "Target Payment Term",
                    "Total Purchase Value  July 25 against the Vendors (INR)",
                    "WAPT Present ",
                    "WAPT Target",
                    "Change - WAPT ",
                    "Accounts Payable per Day",
                    "Improvement in Cash Inventory (CF) on Improvement  of WAPT",
                    "Interest Income foregone on Cash Inventory (CF) @ 5.15% P.A",
                ]

                for col in numeric_columns:
                    if col in display_df.columns:
                        display_df[col] = pd.to_numeric(
                            display_df[col], errors="coerce"
                        )

                # Round numeric columns for better display
                display_df = display_df.round(2)

                # Add formatted INR columns
                formatted_df = self._format_dataframe_for_display(display_df)

                st.dataframe(formatted_df, use_container_width=True)
                st.caption(
                    "💰 Amount columns include both raw values and formatted INR display"
                )

            except Exception as display_error:
                st.error(f"Error displaying results table: {str(display_error)}")
                st.write("Raw results:")
                st.write(result_df)

        # Download options
        st.subheader("💾 Export Results")

        col1, col2 = st.columns(2)

        with col1:
            try:
                # CSV download
                csv = result_df.to_csv(index=False)
                st.download_button(
                    label="📄 Download as CSV",
                    data=csv,
                    file_name="optimized_payment_terms.csv",
                    mime="text/csv",
                )
            except Exception as csv_error:
                st.error(f"CSV download error: {str(csv_error)}")

        with col2:
            try:
                # Excel download
                import io

                buffer = io.BytesIO()

                # Clean DataFrame for Excel export
                excel_df = result_df.copy()

                # Ensure all data is serializable
                for col in excel_df.columns:
                    if excel_df[col].dtype == "object":
                        excel_df[col] = excel_df[col].astype(str)

                with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                    excel_df.to_excel(
                        writer, sheet_name="Optimized Payment Terms", index=False
                    )

                st.download_button(
                    label="📊 Download as Excel",
                    data=buffer.getvalue(),
                    file_name="optimized_payment_terms.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            except Exception as excel_error:
                st.error(f"Excel download error: {str(excel_error)}")

    def _display_interactive_editor(self):
        """Display interactive editor with real-time calculations"""
        st.markdown(
            "**✏️ Interactive Editor - Modify values to see real-time calculations**"
        )

        if st.session_state.editable_result is None:
            st.error("No data to edit")
            return

        # Create editable interface
        edited_df = st.session_state.editable_result.copy()

        # Reset index to ensure clean integer indexing
        edited_df = edited_df.reset_index(drop=True)

        # Create form for editing
        with st.container():
            st.markdown("**Edit Target Payment Terms:**")
            st.info(
                "💡 **Tip**: Modify the payment terms below. Changes will be calculated in real-time!"
            )

            # Create columns for the editing interface
            num_groups = len(edited_df)
            if num_groups == 0:
                st.error("No data groups to edit")
                return

            cols = st.columns(
                min(num_groups, 4)
            )  # Limit to 4 columns max for better layout

            # Track if any values changed
            values_changed = False

            for i, row in edited_df.iterrows():
                col_idx = i % len(cols)  # Wrap around columns if more than 4 groups

                with cols[col_idx]:
                    st.write(f"**{int(row['Current Payment Terms'])} days group**")
                    st.caption(f"Vendors: {int(row['Vendors'])}")
                    st.caption(
                        f"Amount: {self._format_inr_full(row['Total Purchase Value  July 25 against the Vendors (INR)'])}"
                    )

                    try:
                        # Get current value safely
                        current_value = float(row["Target Payment Term"])

                        # Editable Target Payment Term with unique key
                        new_target = st.number_input(
                            "Target Payment Term:",
                            min_value=30.0,
                            max_value=60.0,
                            value=current_value,
                            step=0.1,
                            key=f"payment_term_editor_{i}_{int(row['Current Payment Terms'])}",
                            help=f"Current: {current_value:.1f} days",
                            format="%.1f",
                        )

                        # Check if value changed
                        if abs(new_target - current_value) > 0.01:
                            values_changed = True
                            edited_df.at[i, "Target Payment Term"] = new_target

                    except (ValueError, TypeError) as e:
                        st.error(f"Error with input field: {str(e)}")
                        continue

            # Real-time recalculation when values change
            if values_changed:
                # Recalculate all dependent columns
                self._recalculate_columns(edited_df)
                st.session_state.editable_result = edited_df

                # Show updated metrics
                st.markdown("---")
                st.subheader("📊 Updated Metrics")

                col1, col2, col3, col4 = st.columns(4)

                with col1:
                    actual_avg = (
                        edited_df["Target Payment Term"] * edited_df["Vendors"]
                    ).sum() / edited_df["Vendors"].sum()
                    st.metric("New Average", f"{actual_avg:.2f} days")

                with col2:
                    total_improvement = edited_df[
                        "Improvement in Cash Inventory (CF) on Improvement  of WAPT"
                    ].sum()
                    st.metric(
                        "CF Improvement", self._format_inr_full(total_improvement)
                    )

                with col3:
                    total_interest = edited_df[
                        "Interest Income foregone on Cash Inventory (CF) @ 5.15% P.A"
                    ].sum()
                    st.metric("Interest Income", self._format_inr_full(total_interest))

                with col4:
                    max_change = edited_df["Change - WAPT "].max()
                    st.metric("Max Increase", f"{max_change:.1f} days")

            # Display the updated table
            st.markdown("---")
            st.subheader("📋 Updated Results Table")

            try:
                # Format for display
                display_df = edited_df.copy()

                # Ensure proper numeric formatting
                numeric_columns = [
                    "Vendors",
                    "Current Payment Terms",
                    "Target Payment Term",
                    "Total Purchase Value  July 25 against the Vendors (INR)",
                    "WAPT Present ",
                    "WAPT Target",
                    "Change - WAPT ",
                    "Accounts Payable per Day",
                    "Improvement in Cash Inventory (CF) on Improvement  of WAPT",
                    "Interest Income foregone on Cash Inventory (CF) @ 5.15% P.A",
                ]

                for col in numeric_columns:
                    if col in display_df.columns:
                        display_df[col] = pd.to_numeric(
                            display_df[col], errors="coerce"
                        )

                # Round for display
                display_df = display_df.round(2)

                # Highlight changed rows
                def highlight_changes(row):
                    original_row = st.session_state.optimization_result.iloc[row.name]
                    colors = []
                    for col in row.index:
                        if col == "Target Payment Term":
                            if abs(row[col] - original_row[col]) > 0.01:
                                colors.append(
                                    "background-color: #ffffcc"
                                )  # Light yellow for changed values
                            else:
                                colors.append("")
                        elif col in [
                            "Change - WAPT ",
                            "Improvement in Cash Inventory (CF) on Improvement  of WAPT",
                            "Interest Income foregone on Cash Inventory (CF) @ 5.15% P.A",
                        ]:
                            if abs(row[col] - original_row[col]) > 0.01:
                                colors.append(
                                    "background-color: #e6ffe6"
                                )  # Light green for recalculated values
                            else:
                                colors.append("")
                        else:
                            colors.append("")
                    return colors

                styled_df = display_df.style.apply(highlight_changes, axis=1)
                st.dataframe(styled_df, use_container_width=True)

                # Legend
                st.markdown(
                    """
                **Legend:**
                - 🟡 Yellow: Modified target payment terms
                - 🟢 Green: Recalculated values based on changes
                """
                )

            except Exception as e:
                st.error(f"Error displaying edited table: {str(e)}")
                st.dataframe(edited_df, use_container_width=True)

            # Download updated results
            st.markdown("---")
            st.subheader("💾 Download Updated Results")

            col1, col2 = st.columns(2)

            with col1:
                csv_data = edited_df.to_csv(index=False)
                st.download_button(
                    label="📄 Download Updated CSV",
                    data=csv_data,
                    file_name="edited_payment_optimization.csv",
                    mime="text/csv",
                    key="download_edited_csv",
                )

            with col2:
                # Excel download for edited data
                import io

                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                    edited_df.to_excel(
                        writer, sheet_name="Edited Payment Terms", index=False
                    )

                st.download_button(
                    label="📊 Download Updated Excel",
                    data=buffer.getvalue(),
                    file_name="edited_payment_optimization.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="download_edited_excel",
                )

    def _recalculate_columns(self, df):
        """Recalculate dependent columns based on modified target payment terms"""
        try:
            # Recalculate derived columns
            df[
                "Product of \n(Total Purchase Value  x Target (New) Payment Terms) INR"
            ] = (
                df["Target Payment Term"]
                * df["Total Purchase Value  July 25 against the Vendors (INR)"]
            )

            df["WAPT Target"] = df["Target Payment Term"]
            df["Change - WAPT "] = df["WAPT Target"] - df["WAPT Present "]

            df["Improvement in Cash Inventory (CF) on Improvement  of WAPT"] = (
                df["Change - WAPT "] * df["Accounts Payable per Day"]
            )

            df["Interest Income foregone on Cash Inventory (CF) @ 5.15% P.A"] = (
                df["Improvement in Cash Inventory (CF) on Improvement  of WAPT"]
                * 0.0515
            )

        except Exception as e:
            st.error(f"Error recalculating columns: {str(e)}")

    def _prepare_optimization_data_for_ai(self, result_df):
        """Prepare optimization results data in a format suitable for AI explanation"""
        try:
            # Calculate key metrics
            actual_avg = (
                result_df["Target Payment Term"] * result_df["Vendors"]
            ).sum() / result_df["Vendors"].sum()
            total_improvement = result_df[
                "Improvement in Cash Inventory (CF) on Improvement  of WAPT"
            ].sum()
            total_interest = result_df[
                "Interest Income foregone on Cash Inventory (CF) @ 5.15% P.A"
            ].sum()
            total_vendors = result_df["Vendors"].sum()
            total_purchase_value = result_df[
                "Total Purchase Value  July 25 against the Vendors (INR)"
            ].sum()

            # Create a comprehensive summary
            summary = f"""
            PAYMENT OPTIMIZATION ANALYSIS RESULTS
            
            OVERVIEW METRICS:
            - Total Vendors/Transactions: {total_vendors:,}
            - Total Purchase Value: {self._format_inr_full(total_purchase_value)}
            - Achieved Average Payment Term: {actual_avg:.2f} days
            - Total Cash Flow Improvement: {self._format_inr_full(total_improvement)}
            - Annual Interest Income Potential: {self._format_inr_full(total_interest)}
            
            DETAILED BREAKDOWN BY PAYMENT TERM GROUPS:
            """

            # Add detailed breakdown for each payment term group
            for _, row in result_df.iterrows():
                summary += f"""
            Payment Term Group: {int(row['Current Payment Terms'])} days
            - Vendor Count: {int(row['Vendors'])}
            - Purchase Value: {self._format_inr_full(row['Total Purchase Value  July 25 against the Vendors (INR)'])}
            - Current Payment Terms: {int(row['Current Payment Terms'])} days
            - Optimized Target Terms: {row['Target Payment Term']:.1f} days
            - Payment Term Increase: {row['Change - WAPT ']:.1f} days
            - Daily Payables: {self._format_inr_full(row['Accounts Payable per Day'])}
            - Cash Flow Improvement: {self._format_inr_full(row['Improvement in Cash Inventory (CF) on Improvement  of WAPT'])}
            - Interest Income at 5.15%: {self._format_inr_full(row['Interest Income foregone on Cash Inventory (CF) @ 5.15% P.A'])}
            """

            summary += f"""
            
            CALCULATION METHODOLOGY:
            1. Vendor transactions were grouped by current payment terms (0, 7, 15, 21, 30 days)
            2. Target payment terms were optimized using constraint-based algorithm to maximize cash flow improvement
            3. Constraints: Minimum 30 days, Maximum 60 days payment terms
            4. Cash flow improvement = Change in WAPT × Daily Accounts Payable
            5. Interest income = Cash flow improvement × 5.15% annual rate
            6. Daily Accounts Payable = Total Purchase Value ÷ 30 days
            
            STRATEGIC CONTEXT:
            This optimization extends payment terms strategically while maintaining vendor relationships, 
            maximizing working capital efficiency and generating interest income on improved cash positions.
            """

            return summary

        except Exception as e:
            return f"Error preparing optimization data: {str(e)}"

    def _reset_application(self):
        """Reset application state"""
        st.session_state.data_loaded = False
        st.session_state.chat_history = []
        st.session_state.excel_data = None
        st.session_state.excel_filename = None
        st.session_state.excel_columns = []
        st.session_state.show_plot_interface = False
        st.session_state.plot_suggestion = None
        st.session_state.current_plot = None
        st.session_state.show_payment_optimization = False
        st.session_state.optimization_result = None
        st.session_state.editable_result = None
        st.session_state.show_editor = False

        # Reset handlers
        self.excel_handler = ExcelHandler()
        self.llm_handler = LLMHandler()
        self.plot_generator = PlotGenerator()
        if hasattr(self, "sql_handler"):
            self.sql_handler.close()
        self.sql_handler = SimpleSQLHandler()

        st.rerun()


def main():
    """Main function to run the application"""
    app = ChatToExcelApp()
    app.run()


if __name__ == "__main__":
    main()
