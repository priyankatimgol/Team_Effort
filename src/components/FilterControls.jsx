import { Box, Checkbox, FormControl, InputLabel, ListItemText, MenuItem, OutlinedInput, Select, Button, Chip, CircularProgress } from '@mui/material';

const FilterControls = ({ 
  selectedMonths,
  setSelectedMonths,
  selectedSystems,
  setSelectedSystems,
  selectedEmployee,
  setSelectedEmployee,
  availableMonths,
  availableSystems,
  employees,
  applyFilters,
  applyFiltersLoading = false
}) => {
  const monthOptions = availableMonths ? availableMonths.filter(month => month !== "All") : [];
  const systemOptions = availableSystems ? availableSystems.filter(system => system !== "All") : [];

  const createMultiSelectHandler = (options, setter) => (event) => {
    const value = Array.isArray(event.target.value) ? event.target.value : [];

    if (value.includes("All")) {
      setter(["All"]);
      return;
    }

    if (options.length > 0 && value.length === options.length) {
      setter(["All"]);
      return;
    }

    setter(value);
  };

  const handleSystemChange = createMultiSelectHandler(systemOptions, setSelectedSystems);
  const handleMonthChange = createMultiSelectHandler(monthOptions, setSelectedMonths);

  return (
    <Box sx={{ p: 2, bgcolor: 'grey.50', borderBottom: 1, borderColor: 'divider' }}>
      <Box sx={{ display: 'flex', gap: 2, mb: 2, flexWrap: 'wrap' }}>
        {/* First Filter: System Impacted */}
        <FormControl sx={{ flex: 1, minWidth: 250 }} size="small">
          <InputLabel id="system-select-label">System Impacted</InputLabel>
          <Select
            labelId="system-select-label"
            multiple
            value={selectedSystems || ["All"]}
            onChange={handleSystemChange}
            input={<OutlinedInput label="System Impacted" />}
            renderValue={(selected) => {
              // If "All" is selected or empty array, show "All" text
              if (!selected || selected.length === 0 || selected.includes("All")) {
                return "All";
              }
              // Otherwise show selected systems as chips
              return (
                <Box sx={{ display: 'flex', flexWrap: 'wrap', gap: 0.5 }}>
                  {selected.map((value) => (
                    <Chip key={value} label={value} size="small" />
                  ))}
                </Box>
              );
            }}
          >
            <MenuItem value="All">
              <Checkbox 
                checked={selectedSystems.includes("All")} 
              />
              <ListItemText primary="All" />
            </MenuItem>
            {systemOptions.map((system) => (
              <MenuItem key={system} value={system}>
                <Checkbox 
                  checked={selectedSystems.includes("All") || selectedSystems.indexOf(system) > -1} 
                />
                <ListItemText primary={system} />
              </MenuItem>
            ))}
          </Select>
        </FormControl>

        {/* Second Filter: Month */}
        <FormControl sx={{ flex: 1, minWidth: 250 }} size="small">
          <InputLabel id="month-select-label">Month</InputLabel>
          <Select
            labelId="month-select-label"
            multiple
            value={selectedMonths || ["All"]}
            onChange={handleMonthChange}
            input={<OutlinedInput label="Month" />}
            renderValue={(selected) => {
              // If "All" is selected or empty array, show "All" text
              if (!selected || selected.length === 0 || selected.includes("All")) {
                return "All";
              }
              // Otherwise show selected months as chips
              return (
                <Box sx={{ display: 'flex', flexWrap: 'wrap', gap: 0.5 }}>
                  {selected.map((value) => (
                    <Chip key={value} label={value} size="small" />
                  ))}
                </Box>
              );
            }}
          >
            <MenuItem value="All">
              <Checkbox 
                checked={selectedMonths.includes("All")} 
              />
              <ListItemText primary="All" />
            </MenuItem>
            {monthOptions.map((month) => (
              <MenuItem key={month} value={month}>
                <Checkbox 
                  checked={selectedMonths.includes("All") || selectedMonths.indexOf(month) > -1} 
                />
                <ListItemText primary={month} />
              </MenuItem>
            ))}
          </Select>
        </FormControl>

        {/* Third Filter: Delivery SPOC (Employee) */}
        <FormControl sx={{ flex: 1, minWidth: 250 }} size="small">
          <InputLabel id="employee-select-label">Delivery SPOC</InputLabel>
          <Select
            labelId="employee-select-label"
            value={selectedEmployee || "All"}
            onChange={(e) => setSelectedEmployee(e.target.value)}
            label="Delivery SPOC"
          >
            <MenuItem value="All">All Employees</MenuItem>
            {employees && employees.map(emp => (
              <MenuItem key={emp} value={emp}>{emp}</MenuItem>
            ))}
          </Select>
        </FormControl>
      </Box>

      <Button
        variant="contained"
        fullWidth
        onClick={applyFilters}
        disabled={applyFiltersLoading}
        size="large"
        startIcon={applyFiltersLoading ? <CircularProgress size={18} color="inherit" /> : null}
      >
        {applyFiltersLoading ? 'Applying Filters...' : 'Apply Filters'}
      </Button>
    </Box>
  );
};

export default FilterControls;
