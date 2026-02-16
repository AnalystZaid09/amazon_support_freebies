import streamlit as st
import pandas as pd
import io

# Configure page
st.set_page_config(
    page_title="Amazon Support Freebies Report",
    page_icon="🎁",
    layout="wide"
)

# Title
st.title("🎁 Amazon Support Freebies Report Dashboard")
st.markdown("### Buy One Get One Analysis")
st.markdown("---")

# Create two columns for file uploaders
col1, col2 = st.columns(2)

with col1:
    st.subheader("📁 Step 1: Upload Order Data")
    order_file = st.file_uploader(
        "Upload order data file (TXT format)", 
        type=['txt'],
        key="order_file",
        help="Upload the tab-separated order data file"
    )

with col2:
    st.subheader("📋 Step 2: Upload Purchase Master (PM)")
    pm_file = st.file_uploader(
        "Upload Purchase Master file (Excel format)", 
        type=['xlsx', 'xls'],
        key="pm_file",
        help="Upload the Excel file containing SKU to Brand mapping"
    )

st.markdown("---")

if order_file is not None and pm_file is not None:
    try:
        # Read the order file
        df = pd.read_csv(
            order_file,
            sep="\t",
            encoding="utf-8",
            dtype={"ship-postal-code": str}
        )
        
        st.success(f"✅ Order data loaded: {len(df)} records")
        
        # Remove rows where product-name is exactly "-"
        df = df[df["product-name"] != "-"]
        st.info(f"ℹ️ After removing invalid product names: {len(df)} records")
        
        # Remove cancelled orders
        df = df[~df["item-status"].str.strip().str.lower().eq("cancelled")]
        st.info(f"ℹ️ After removing cancelled orders: {len(df)} records")
        
        # Read the PM (Product Master) file
        pm = pd.read_excel(pm_file)
        st.success(f"✅ Product Master loaded: {len(pm)} products")
        
        # Map Brand from PM file using ASIN
        df["asin"] = df["asin"].astype(str)
        pm["ASIN"] = pm["ASIN"].astype(str)
        
        asin_brand_map = (
            pm.drop_duplicates(subset="ASIN")
              .set_index("ASIN")["Brand"]
        )
        
        df["Brand"] = df["asin"].map(asin_brand_map)
        
        # Filter only orders with promotion-ids containing "buy" (BOGO - Buy One Get One)
        df = df[
            df["promotion-ids"]
            .astype(str)
            .str.contains("buy", case=False, na=False)
        ]
        
        st.success(f"✅ Final data after filtering (Buy 1 Get 1 promotions only): {len(df)} records")
        
        # Convert discount column to numeric
        df["item-promotion-discount"] = pd.to_numeric(
            df["item-promotion-discount"], 
            errors="coerce"
        )
        
        # Sidebar for brand selection
        st.sidebar.header("🎯 Filter Options")
        
        # Get unique brands (excluding NaN)
        brands = sorted(df[df['Brand'].notna()]['Brand'].unique().tolist())
        
        # Brand selection
        selected_brands = st.sidebar.multiselect(
            "Select Brand(s)",
            options=brands,
            default=brands,
            help="Select one or more brands to filter the data"
        )
        
        # Tabs for different reports
        tab1, tab2, tab3 = st.tabs(["📋 Master Report", "🔍 Brand Filtered Report", "📊 Pivot Table Report"])
        
        # ============= TAB 1: MASTER REPORT =============
        with tab1:
            st.header("Master Report - Support Freebies (BOGO)")
            st.write(f"**Total Records:** {len(df)}")
            st.write(f"**Date Range:** {df['purchase-date'].min()} to {df['purchase-date'].max()}")
            
            # Display master data
            st.dataframe(df, use_container_width=True, height=400)
            
            # Download button for master report
            @st.cache_data
            def convert_df_to_excel(dataframe, sheet_name='Report'):
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                    dataframe.to_excel(writer, index=False, sheet_name=sheet_name)
                return output.getvalue()
            
            excel_data = convert_df_to_excel(df, 'Master Report')
            
            st.download_button(
                label="📥 Download Master Report (Excel)",
                data=excel_data,
                file_name="support_freebies_master_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        
        # ============= TAB 2: BRAND FILTERED REPORT =============
        with tab2:
            st.header("Brand Filtered Report - Support Freebies")
            
            if selected_brands:
                # Filter data by selected brands
                filtered_df = df[df['Brand'].isin(selected_brands)].copy()
                
                st.write(f"**Selected Brands:** {', '.join(selected_brands)}")
                st.write(f"**Filtered Records:** {len(filtered_df)}")
                
                # Show some statistics
                col1, col2, col3, col4 = st.columns(4)
                with col1:
                    st.metric("Total Orders", len(filtered_df))
                with col2:
                    total_discount = filtered_df["item-promotion-discount"].sum()
                    st.metric("Total Discount", f"₹{total_discount:,.2f}")
                with col3:
                    base_amount = total_discount / 1.18
                    st.metric("Base Amount (excl. GST)", f"₹{base_amount:,.2f}")
                with col4:
                    avg_discount = filtered_df["item-promotion-discount"].mean()
                    st.metric("Avg Discount", f"₹{avg_discount:,.2f}")
                
                # Display filtered data
                st.dataframe(filtered_df, use_container_width=True, height=400)
                
                # Download button for filtered report
                filtered_excel = convert_df_to_excel(filtered_df, 'Filtered Report')
                
                st.download_button(
                    label="📥 Download Filtered Report (Excel)",
                    data=filtered_excel,
                    file_name=f"support_freebies_filtered_{'_'.join(selected_brands[:3])}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            else:
                st.warning("⚠️ Please select at least one brand from the sidebar.")
        
        # ============= TAB 3: PIVOT TABLE REPORT =============
        with tab3:
            st.header("Pivot Table Report - Support Freebies by Brand")
            
            # Create pivot table for selected brands
            if selected_brands:
                pivot_df = df[df['Brand'].isin(selected_brands)].copy()
            else:
                pivot_df = df.copy()
            
            # Create Pivot Table
            pivot_table = (
                pivot_df.pivot_table(
                    index="Brand",
                    values="item-promotion-discount",
                    aggfunc="sum"
                )
                .reset_index()
            )
            
            # Add Base Amount Column (excluding GST 18%)
            pivot_table["Base Amount"] = (
                pivot_table["item-promotion-discount"] / 1.18
            )
            
            # Add Grand Total Row
            grand_total_discount = pivot_table["item-promotion-discount"].sum()
            grand_total_base = pivot_table["Base Amount"].sum()
            
            grand_total_row = pd.DataFrame({
                'Brand': ['Grand Total'],
                'item-promotion-discount': [grand_total_discount],
                'Base Amount': [grand_total_base]
            })
            pivot_table = pd.concat([pivot_table, grand_total_row], ignore_index=True)
            
            # Format the columns
            pivot_table['item-promotion-discount'] = pivot_table['item-promotion-discount'].round(2)
            pivot_table['Base Amount'] = pivot_table['Base Amount'].round(2)
            
            # Display pivot table with formatting
            st.dataframe(
                pivot_table.style.format({
                    'item-promotion-discount': '₹{:,.2f}',
                    'Base Amount': '₹{:,.2f}'
                }).background_gradient(subset=['item-promotion-discount', 'Base Amount'], cmap='YlOrRd'),
                use_container_width=True,
                height=400
            )
            
            # Show explanation
            st.info("💡 **Base Amount** = Total Discount / 1.18 (Excluding 18% GST)")
            
            # Create visualization
            st.subheader("📈 Support Freebies Distribution by Brand")
            
            # Remove Grand Total for chart
            chart_data = pivot_table[pivot_table['Brand'] != 'Grand Total'].copy()
            
            if not chart_data.empty:
                col_a, col_b = st.columns(2)
                
                with col_a:
                    st.write("**Total Discount (with GST)**")
                    st.bar_chart(
                        chart_data.set_index('Brand')['item-promotion-discount'],
                        height=300
                    )
                
                with col_b:
                    st.write("**Base Amount (excl. GST)**")
                    st.bar_chart(
                        chart_data.set_index('Brand')['Base Amount'],
                        height=300
                    )
            
            # Download button for pivot table
            pivot_excel = convert_df_to_excel(pivot_table, 'Pivot Table')
            
            st.download_button(
                label="📥 Download Pivot Table (Excel)",
                data=pivot_excel,
                file_name="support_freebies_pivot_table.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        
    except Exception as e:
        st.error(f"❌ Error processing files: {str(e)}")
        st.exception(e)

else:
    # Instructions when no file is uploaded
    st.info("👆 Please upload both files to get started")
    
    st.markdown("""
    ### Instructions:
    
    1. **Upload Order Data File** (TXT format)
       - Tab-separated order data from Amazon
       - Should contain columns: asin, product-name, item-status, promotion-ids, item-promotion-discount
    
    2. **Upload Purchase Master (PM) File** (Excel format)
       - Contains ASIN to Brand mapping
       - Should have columns: ASIN, Brand
    
    3. **Data Processing:**
       - Removes invalid product names (product-name = "-")
       - Removes cancelled orders
       - Filters only orders with "Buy" in promotion codes (BOGO - Buy One Get One)
       - Maps brands using ASIN from PM file
    
    4. **Three Reports Available:**
       - **Master Report**: Complete filtered dataset of support freebies
       - **Brand Filtered Report**: Filter by specific brands with statistics
       - **Pivot Table Report**: Summary by brand with Base Amount (excl. GST)
    
    5. **Download:** Each report can be downloaded as Excel file
    
    ### Data Flow:
    ```
    Order Data → Remove Invalid Products → Remove Cancelled → 
    Filter Buy 1 Get 1 Promotions (Buy) → Map Brands → Generate Reports
    ```
    
    ### Key Metrics:
    - **Total Discount**: Sum of all item-promotion-discount (including GST)
    - **Base Amount**: Total Discount / 1.18 (excluding 18% GST)
    - **Support Freebies**: Buy One Get One (BOGO) promotions
    """)

# Footer
st.markdown("---")
st.markdown("*Amazon Support Freebies Dashboard - Version 1.0*")