import { createSignal } from 'solid-js';
import { FiGrid } from '@eywaria-libs/icons/fi';
import {
  Box,
  Button,
  Card,
  CardContent,
  CardHeader,
  Paper,
  TextField,
  Typography,
} from '@eywaria-libs/ui-library';

export function App() {
  const [status, setStatus] = createSignal('Ready');
  const [inputValue, setInputValue] = createSignal('Hello from Add-in!');

  const handleWriteToCell = async () => {
    try {
      await Excel.run(async (context) => {
        const range = context.workbook.getSelectedRange();
        range.values = [[inputValue()]];
        range.format.autofitColumns();
        await context.sync();
        setStatus(`Wrote "${inputValue()}" to selected cell`);
      });
    } catch (error) {
      setStatus(`Error: ${(error as Error).message}`);
    }
  };

  const handleReadSelection = async () => {
    try {
      await Excel.run(async (context) => {
        const range = context.workbook.getSelectedRange();
        range.load('values, address');
        await context.sync();
        setStatus(`Address: ${range.address}\nValues: ${JSON.stringify(range.values)}`);
      });
    } catch (error) {
      setStatus(`Error: ${(error as Error).message}`);
    }
  };

  const handleCreateTable = async () => {
    try {
      await Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getActiveWorksheet();
        const range = sheet.getRange('A1:C4');
        range.values = [
          ['Name', 'Age', 'City'],
          ['Alice', 30, 'New York'],
          ['Bob', 25, 'London'],
          ['Charlie', 35, 'Tokyo'],
        ];
        const table = sheet.tables.add(range, true);
        table.name = 'SampleTable';
        table.getRange().format.autofitColumns();
        await context.sync();
        setStatus('Created sample table at A1:C4');
      });
    } catch (error) {
      setStatus(`Error: ${(error as Error).message}`);
    }
  };

  const handleHighlightRange = async () => {
    try {
      await Excel.run(async (context) => {
        const range = context.workbook.getSelectedRange();
        range.format.fill.color = '#FFFF00';
        range.format.font.bold = true;
        range.load('address');
        await context.sync();
        setStatus(`Highlighted ${range.address}`);
      });
    } catch (error) {
      setStatus(`Error: ${(error as Error).message}`);
    }
  };

  return (
    <Box sx={{ display: 'flex', flexDirection: 'column', gap: 2, p: 2, maxWidth: '100%' }}>
      <Box sx={{ display: 'flex', alignItems: 'center', gap: 1 }}>
        <FiGrid size={22} />
        <Typography variant="h5">Excel Add-in Template</Typography>
      </Box>
      <Typography variant="body2" color="textSecondary">
        Task pane with shared runtime — custom functions share state with this UI.
      </Typography>

      <Card variant="outlined">
        <CardHeader title="Write to Cell" titleTypographyProps={{ variant: 'subtitle2' }} />
        <CardContent sx={{ display: 'flex', flexDirection: 'column', gap: 1 }}>
          <TextField
            label="Value to write"
            size="sm"
            value={inputValue()}
            onChange={(event) => setInputValue((event.target as HTMLInputElement).value)}
          />
          <Button variant="contained" onClick={handleWriteToCell}>
            Write to Selected Cell
          </Button>
        </CardContent>
      </Card>

      <Card variant="outlined">
        <CardHeader title="Actions" titleTypographyProps={{ variant: 'subtitle2' }} />
        <CardContent sx={{ display: 'flex', flexDirection: 'column', gap: 1 }}>
          <Button variant="outlined" onClick={handleReadSelection}>
            Read Selection
          </Button>
          <Button variant="outlined" onClick={handleCreateTable}>
            Create Sample Table
          </Button>
          <Button variant="outlined" onClick={handleHighlightRange}>
            Highlight Selection
          </Button>
        </CardContent>
      </Card>

      <Card variant="outlined">
        <CardHeader title="Status" titleTypographyProps={{ variant: 'subtitle2' }} />
        <CardContent>
          <Paper
            variant="outlined"
            sx={{
              p: 1,
              fontFamily: 'monospace',
              fontSize: '0.75rem',
              whiteSpace: 'pre-wrap',
              wordBreak: 'break-all',
            }}
          >
            {status()}
          </Paper>
        </CardContent>
      </Card>
    </Box>
  );
}
