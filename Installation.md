## Installation and Usage of the 'Classi' Function  

This wiki page provides a detailed guide on how to install and use the "Classi" macro. The macro is designed to analyze a numerical dataset and generate a frequency table with descriptive statistics.  

### **Prerequisites:**  

- Microsoft Excel  
- Access to the GitHub repository: [[Excel-Sturges](https://github.com/im4nust/Excel_Sturges.git)](https://github.com/im4nust/Excel_Sturges.git)  

### **Installation Steps:**  

1. **Clone the Repository:**  
   Start by cloning the GitHub repository containing the macro code.  

2. **Open the Macro File:**  
   After cloning the repository, open a new Excel file and import the `Classi.bas` module containing the VBA code. This file includes the `Classi` function for data analysis and classification.  

3. **Import the Function into Excel:**  
    - Open a new Excel workbook.  
    - Press `ALT + F11` to open the VBA editor.  
    - From the menu, select `Insert` > `Module`.  
    - Copy and paste the macro code from the cloned file into the newly created VBA module.  
      Alternatively:  
    - Import the module directly by selecting `File` > `Import` and choosing `Classi.bas` from the cloned project folder.  

4. **Using the Macro:**  
    - Return to the Excel worksheet.  
    - Select the range of cells containing the numerical data you want to analyze.  
    - In an empty cell, enter the following formula: `=Classi(data_range)`, replacing `data_range` with the reference to the selected cell range.  
    - Press `Enter`.  

### **Results:**  

The macro will generate a table with the following information:  

- **Classes `k`:** The number of classes calculated based on the dataset size.  
- **Intervals:** The lower (`From`) and upper (`To`) bounds of each class interval.  
- **Frequency:** The number of data points in each interval.  
- **Percentage:** The proportion of data points in each interval relative to the total.  

In addition to the frequency table, the macro will also calculate and display the following descriptive statistics:  

- Sample size  
- Minimum  
- Maximum  
- Mean  
- Standard deviation  
- Variance  

### **Important Notes:**  

- Ensure that the input data is numerical. The macro may return errors if the cell range contains text or non-numerical data types.  
- The number of classes (`k`) is automatically calculated using Sturges' rule.  
- You can customize the macro code to modify the `k` calculation method or add other functionalities.  

### **Example:**  

If the data range is `A1:A100`, the formula to use the macro would be: `=Classi(A1:A100)`.  

This guide provides a general overview of installing and using the "Classi" macro. For more detailed information, refer to the source code and documentation in the GitHub repository.  

![Example](images/example.png)