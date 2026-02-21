# Genetic Algorithm for Optimal Power Flow (OPF)

This project implements a **Genetic Algorithm (GA)** to solve the **Optimal Power Flow (OPF)** problem using **PowerWorld Simulator**. The Python script automates the simulation via the COM interface (`win32com.client`) to find the optimal active power generation (`GenMW`) configuration that minimizes the total generation cost while strictly maintaining all system constraints.

> **Note:** This codebase represents a conceptual implementation inspired by the research paper: *"Optimal Power Flow with Applications of Genetic Algorithm and PowerWorld Simulator"*, available on IEEE Xplore: [https://ieeexplore.ieee.org/document/10561936/]

## 🚀 Concept & Features

The algorithm uses continuous variable encoding to represent the generation outputs. It evaluates the fitness (investment cost) by combining actual production costs from PowerWorld with heavy penalty functions for any system constraint violations.

- **Automated PowerWorld Integration**: Uses the COM interface to interact with PowerWorld Simulator (`.pwb` and `.pwd` files), programmatically updating generator data.
- **Genetic Algorithm Structure**:
  - **Selection**: Uses Roulette Wheel Selection (probability based on cost fitness) and Elitism (keeping the best top performers across iterations).
  - **Crossover**: 2-Point Crossover with automated position shuffling if selected parents are identical.
  - **Mutation**: Features a dynamic mutation rate mechanism designed to escape local optima when the best cost stagnates over multiple iterations.
- **Constraint Handling (Penalty Method)**:
  - Branch capacity limits (MVA and %). Violations trigger high investment cost penalties.
  - Generator active power limits (Max/Min MW bounds).
  - Bus voltage limits (PU Volt between 0.95 and 1.05 p.u.).
- **Visualization & Notifications**: Continuously plots the convergence curve (cost vs. iterations) using `matplotlib` and plays a notification sound upon convergence using `sounddevice`.

## 🛠 Prerequisites

1. **Python 3.x**
2. **PowerWorld Simulator** (installed and fully licensed on the Windows machine; the script interacts directly with the simulator GUI).
3. **Required Python Packages**:
   Install the necessary dependencies using pip:
   ```bash
   pip install pywin32 pandas numpy matplotlib prettytable sounddevice
   ```

## ⚙️ Configuration & Usage

1. Open `main.py` and modify the hardcoded file paths to match your actual PowerWorld system files and initial configuration table:
   ```python
   # File Path Setup in main.py
   case_file = r"C:\path\to\your\case.pwb"
   oneline_file = r"C:\path\to\your\oneline.pwd"
   csv_file = r"C:\path\to\your\gen_data.csv"
   ```
2. The `csv_file` should contain two columns corresponding to the Generator IDs and the Bus numbers connected to them.
3. Once the environment is properly configured, execute the script:
   ```bash
   python main.py
   ```
4. The script will automatically trigger PowerWorld, run iterative `SolvePowerFlow(RECTNEWT)` calculations, and evaluate combinations. It stops automatically if the exact minimum investment cost repeats `300` consecutive times, finalizing the algorithm.

## 📊 Output

When the algorithm converges:
- A visual plot of the iterations vs. **Investment Cost (USD)** is shown.
- The optimized `GenMW` values are written to the terminal and updated in the PowerWorld model.
- A notification tone is played.
