import { Dialog, DialogTitle, DialogContent, DialogActions } from "@mui/material";
import {
  Typography,
  Button,
  Box,
  Chip,
  Table,
  TableBody,
  TableCell,
  TableContainer,
  TableHead,
  TableRow,
 
} from '@mui/material';

const EmployeeDetailsModal = ({  open,onClose ,employeeName,employeeDetails,formatCellValue}) => {
  return (
        <Dialog open={open} onClose={onClose} maxWidth="xl" fullWidth>
  <DialogTitle sx={{ 
    bgcolor: 'primary.main', 
    color: 'white',
    fontWeight: 600,
    fontSize: '1.25rem'
  }}>
    Employee Details - {employeeName}
  </DialogTitle>

  <DialogContent dividers sx={{ p: 0 }}>
    {employeeDetails.length > 1 ? (
      <TableContainer sx={{ maxHeight: 500 }}>
        <Table stickyHeader size="small" sx={{ 
          '& .MuiTableCell-root': { 
            border: '1px solid #e0e0e0',
            padding: '12px 16px',
            fontSize: '0.875rem',
            whiteSpace: 'nowrap'
          }
        }}>
          <TableHead>
            <TableRow>
              {employeeDetails[0].map((h, i) => (
                <TableCell 
                  key={i} 
                  sx={{ 
                    fontWeight: 600,
                    bgcolor: '#f5f5f5',
                    color: '#424242',
                    fontSize: '0.875rem',
                    borderBottom: '2px solid #e0e0e0',
                    position: 'sticky',
                    top: 0,
                    zIndex: 10,
                    minWidth: '120px'
                  }}
                >
                  {formatCellValue(h)}
                </TableCell>
              ))}
            </TableRow>
          </TableHead>

          <TableBody>
            {employeeDetails.slice(1).map((row, rIndex) => (
              <TableRow 
                key={rIndex}
                hover
                sx={{
                  '&:hover': {
                    bgcolor: '#f5f5f5'
                  },
                  '&:nth-of-type(even)': {
                    bgcolor: '#fafafa'
                  }
                }}
              >
                {row.map((cell, cIndex) => (
                  <TableCell 
                    key={cIndex}
                    sx={{
                      color: '#616161',
                      fontSize: '0.875rem',
                      minWidth: '120px'
                    }}
                  >
                    {formatCellValue(cell)}
                  </TableCell>
                ))}
              </TableRow>
            ))}
          </TableBody>
        </Table>
      </TableContainer>
    ) : (
      <Typography sx={{ p: 3, textAlign: 'center', color: 'text.secondary' }}>
        No records found
      </Typography>
    )}
  </DialogContent>

  <DialogActions sx={{ p: 2, bgcolor: 'grey.50' }}>
    <Button 
      onClick={onClose}
      variant="contained"
      size="medium"
    >
      Close
    </Button>
  </DialogActions>
</Dialog>
  )
}

export default EmployeeDetailsModal