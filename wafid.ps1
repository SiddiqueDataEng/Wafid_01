# Define paths and requirements
$envName = "venv"  # Name of the virtual environment
$requirementsFile = "requirements.txt"  # Name of the file containing dependencies
$scriptToRun = "Wafid_OutPut.py"  # Name of the script to run

# Function to create virtual environment
function Create-VirtualEnv {
    Write-Host "Creating virtual environment..."
    python -m venv $envName
    if ($LASTEXITCODE -ne 0) {
        Write-Error "Failed to create virtual environment. Ensure Python is installed and available."
        exit 1
    }
}

# Function to activate virtual environment
function Activate-VirtualEnv {
    Write-Host "Activating virtual environment..."
    $activateScript = ".\$envName\Scripts\Activate.ps1"
    if (-Not (Test-Path $activateScript)) {
        Write-Error "Activation script not found. Check the virtual environment setup."
        exit 1
    }
    . $activateScript
}

# Function to install required libraries
function Install-RequiredLibraries {
    if (Test-Path $requirementsFile) {
        Write-Host "Installing necessary libraries from $requirementsFile..."
        # Ensure pip is up-to-date before installing
        pip install --upgrade pip
        if ($LASTEXITCODE -ne 0) {
            Write-Error "Failed to upgrade pip. Check your internet connection and permissions."
            exit 1
        }
        
        # Install libraries and log output
        pip install -r $requirementsFile --log install_log.txt
        if ($LASTEXITCODE -ne 0) {
            Write-Error "Failed to install libraries. Check the install_log.txt for details."
            exit 1
        }
    } else {
        Write-Host "$requirementsFile not found. Skipping library installation."
    }
}

# Function to verify if necessary libraries are installed
function Verify-RequiredLibraries {
    Write-Host "Verifying necessary libraries..."
    $requiredLibs = @(
        "datetime", 
        "pandas", 
        "selenium", 
        "webdriver-manager", 
        "tk", 
        "openpyxl"
        
    )
    foreach ($lib in $requiredLibs) {
        $result = pip show $lib
        if (-Not $result) {
            Write-Host "Library $lib is missing, installing now..."
            pip install $lib
            if ($LASTEXITCODE -ne 0) {
                Write-Error "Failed to install $lib. Check your internet connection and permissions."
                exit 1
            } else {
                Write-Host "$lib has been installed."
            }
        } else {
            Write-Host "$lib is already installed."
        }
    }
}


# Function to run the Python script
function Run-PythonScript {
    Write-Host "Running $scriptToRun..."
    if (Test-Path $scriptToRun) {
        python $scriptToRun
        if ($LASTEXITCODE -ne 0) {
            Write-Error "Script execution failed. Check the script for errors."
            exit 1
        }
    } else {
        Write-Error "$scriptToRun not found. Ensure the script exists in the current directory."
        exit 1
    }
}

# Main logic to check if the virtual environment exists and proceed accordingly
if (!(Test-Path $envName)) {
    # Create virtual environment and set up the environment
    Create-VirtualEnv
    Activate-VirtualEnv
    Install-RequiredLibraries
    Verify-RequiredLibraries  # Check if all required libraries are installed
}

# If the virtual environment exists, just activate it and check the libraries
else {
    Activate-VirtualEnv
    Verify-RequiredLibraries  # Check if all required libraries are installed
}

# Run the Python script
Run-PythonScript
