import React, { useState,useEffect } from 'react';
import { Box, Card, CardContent, Typography, Grid, Drawer, List, ListItem, ListItemButton, ListItemIcon, ListItemText, Table, TableBody, TableCell, TableContainer, TableHead, TableRow, Button, Avatar, } from '@mui/material';
import { BusinessCenterOutlined, ExitToApp, HomeOutlined, BarChartOutlined, PeopleAltOutlined, DescriptionOutlined } from '@mui/icons-material';
import { LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, AreaChart, Area } from 'recharts';
import { createTheme, ThemeProvider } from '@mui/material/styles';
import * as XLSX from "xlsx";

function usePortfolioFromNAV(filePath) {
  const [portfolioData, setPortfolioData] = useState([]);

  const loadExcel = async () => {
    const response = await fetch(filePath);
    const arrayBuffer = await response.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, { type: "array" });
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];

    let rawData = XLSX.utils.sheet_to_json(worksheet);
    rawData = rawData.sort((a, b) => new Date(a["NAV Date"]) - new Date(b["NAV Date"]));

    const firstNAV = rawData[0]["NAV (Rs)"];
    let prevNAV = firstNAV;
    let peakNAV = firstNAV;

    const processed = rawData.map((row, i) => {
      const currentNAV = row["NAV (Rs)"];
      const returns = i === 0 ? 0 : ((currentNAV / prevNAV - 1) * 100);
      const cumulative = (currentNAV / firstNAV) * 100;
      peakNAV = Math.max(peakNAV, currentNAV);
      const drawdown = ((currentNAV - peakNAV) / peakNAV) * 100;
      prevNAV = currentNAV;

      // Format date as "MMM YYYY"
      const options = { year: 'numeric', month: 'short' };
      const formattedDate = new Date(row["NAV Date"]).toLocaleDateString('en-US', options);

      return {
        date: formattedDate,
        nav: currentNAV,
        returns: +returns.toFixed(2),
        cumulative: +cumulative.toFixed(2),
        drawdown: +drawdown.toFixed(2),
      };
    });

    setPortfolioData(processed);
  };

  return { portfolioData, loadExcel };
}

const theme = createTheme({
  palette: {
    primary: {
      main: '#16a34a',
    },
    secondary: {
      main: '#dc2626',
    },
  },
});

const blogPosts = [
  {
    id: 1,
    title: "CM Fixed Income: Exiting Banking & PSU to Add a New Gilt Fund",
    date: "Apr 18, 2024",
    excerpt: "We are increasing the duration of our Fixed Income portfolio to reflect the current macro conditions. We want to take advantage of the current higher rates to further increase the duration of the Gilt funds we hold.",
    category: "Fixed Income"
  },
  {
    id: 2,
    title: "Craftsman Automation: Poised for Growth Amid Temporary Headwinds",
    date: "Apr 05, 2024",
    excerpt: "Unlock this post by trail. Craftsman Automation excels in making precise parts for cars and machines. Amidst temporary headwinds, looks resilient with a focus on growth and innovation.",
    category: "Equity Research"
  },
  {
    id: 3,
    title: "The Focused Way of Investing: Our Four-Quadrant Strategy and FY24 Review",
    date: "Apr 03, 2024",
    excerpt: "FY24 brought us a 42% gain in our Capitalmind Focused portfolio, gently outperforming the Nifty's 29%. It's been a bit of a rollercoaster, especially these last few months, but that's part of the equity investing.",
    category: "Strategy"
  },
  {
    id: 4,
    title: "A Small CAD for India, Yet Again",
    date: "Mar 27, 2024",
    excerpt: "Yet again, India's Current Account Deficit is a mere 10 bps in the quarter (Dec 2023), less than levels more than a decade back, and less than 2017-18 too. Why not of gold? It's not really a current account import.",
    category: "Market Analysis"
  },
  {
    id: 5,
    title: "Poonawalla Fincorp: One right step at a time",
    date: "Mar 25, 2024",
    excerpt: "There are some winning patterns in investing that keep repeating. One such pattern is when a big company buys a struggling company, fixes old problems, and brings in new leadership to run the business.",
    category: "Stock Analysis"
  },
  {
    id: 6,
    title: "CM Focused: Reducing our allocation to smallcaps & increasing cash",
    date: "Mar 18, 2024",
    excerpt: "In the last few days, we have seen increased volatility in the mid and small-cap space. We believe this is just the beginning of a potential correction in the smallcap space.",
    category: "Portfolio Update"
  }
];

const drawerWidth = 280;

const PortfolioApp = () => {
  const [activeTab, setActiveTab] = useState('home');

  const menuItems = [
    { text: 'Home', icon: <HomeOutlined />, key: 'home' },
    { text: 'Portfolios', icon: <BusinessCenterOutlined />, key: 'portfolios' },
    { text: 'Experimentals', icon: <BarChartOutlined />, key: 'experimentals' },
    { text: 'Stack Archives', icon: <DescriptionOutlined />, key: 'archives' },
    { text: 'Refer a friend', icon: <PeopleAltOutlined />, key: 'refer' }
  ];

  const tableHeaders = [
    "NAME", "YTD", "1D", "1W", "1M", "3M", "6M", "1Y", "3Y", "5Y", "DD", "MAXDD"
  ];

  const rowData = [
    "Focused", "-1.7%", "0.1%", "2.9%", "7.6%", "2.2%", "10.1%",
    "43.5%", "23.9%", "22.5%", "-2.6%", "-40.3%"
  ];
  const niftyRow = [
    "NIFTY50", "3.1%", "0.1%", "1.1%", "1.4%", "4.4%", "16.2%",
    "26.2%", "16.0%", "14.5%", "-1.5%", "-38.4%"
  ];
  const getColor = (value) => {
    if (typeof value === "string" && value.includes("%")) {
      return parseFloat(value) < 0 ? "#dc2626" : "#16a34a";
    }
    return "inherit";
  };



  const Sidebar = () => (
    <Drawer
      variant="permanent"
      sx={{
        width: 100,
        flexShrink: 0,
        '& .MuiDrawer-paper': {
          width: drawerWidth,
          boxSizing: 'border-box',
        },
      }}
    >
      <Box sx={{ p: 3, borderBottom: '1px solid #e0e0e0' }}>
        <Box sx={{ display: 'flex', alignItems: 'center', gap: 2 }}>
          <Avatar sx={{ bgcolor: 'white', width: 32, height: 32 }}>
            <Typography variant="body2" fontWeight="bold" sx={{ color: '#000' }} fontSize={30}>C,</Typography>
          </Avatar>
          <Box>
            <Typography variant="h6" fontWeight="bold" sx={{ mb: 0, lineHeight: 1 }}>capitalmind</Typography>
            <Typography variant="caption" color="primary" sx={{ lineHeight: 1 }}>premium</Typography>
          </Box>
        </Box>
      </Box>

      <List sx={{ mt: 2 }}>
        {menuItems.map((item) => (
          <ListItem key={item.key} disablePadding sx={{ px: 2 }}>
            <ListItemButton
              selected={activeTab === item.key}
              onClick={() => setActiveTab(item.key)}
              sx={{
                borderRadius: 2,
                mb: 0.5,
                '&.Mui-selected': {
                  backgroundColor: '#f5f5f5',
                },
              }}
            >
              <ListItemIcon sx={{ color: activeTab === item.key ? '#16a34a' : 'inherit' }}>
                {item.icon}
              </ListItemIcon>
              <ListItemText
                primary={item.text}
                sx={{
                  '& .MuiTypography-root': {
                    fontWeight: activeTab === item.key ? 600 : 400
                  }
                }}
              />
            </ListItemButton>
          </ListItem>
        ))}
      </List>
    </Drawer>
  );

  const HomePage = () => (
    <Box component="main" sx={{ flexGrow: 1, p: 3, ml: `${drawerWidth}px` }}>
      <Typography variant="h4" gutterBottom fontWeight="bold">
        Home
      </Typography>

      {/* Quick Action Cards */}
      <Grid container spacing={3} >
        <Grid item flex={1}>
          <Card sx={{ height: '100%', cursor: 'pointer', '&:hover': { boxShadow: 4 } }}>
            <CardContent>
              <Box sx={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', mb: 2 }}>
                <Typography variant="h6" fontWeight="600">Get started</Typography>
                <ExitToApp fontSize="small" color="disabled" />
              </Box>
              <Typography variant="body2" color="text.secondary">
                Read our getting started guide to get the most out of your Capitalmind subscription.
              </Typography>
            </CardContent>
          </Card>
        </Grid>

        <Grid item flex={1} minWidth={40}>
          <Card sx={{ height: '100%', cursor: 'pointer', '&:hover': { boxShadow: 4 } }}>
            <CardContent>
              <Box sx={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', mb: 2 }}>
                <Typography variant="h6" fontWeight="600">Community</Typography>
                <ExitToApp fontSize="small" color="disabled" />
              </Box>
              <Typography variant="body2" color="text.secondary">
                Join the conversation on our exclusive community on Slack for Capitalmind Premium subscribers.
              </Typography>
            </CardContent>
          </Card>
        </Grid>

        <Grid item flex={1} minWidth={40}>
          <Card sx={{ height: '100%', cursor: 'pointer', '&:hover': { boxShadow: 4 } }}>
            <CardContent>
              <Box sx={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', mb: 2 }}>
                <Typography variant="h6" fontWeight="600">Visit website</Typography>
                <ExitToApp fontSize="small" color="disabled" />
              </Box>
              <Typography variant="body2" color="text.secondary">
                Keep up with our latest content on our website.
              </Typography>
            </CardContent>
          </Card>
        </Grid>
      </Grid>

      {/* Latest Posts Section */}
      <Card sx={{ backgroundColor: 'transparent', boxShadow: 'none' }}>
        <CardContent sx={{ p: 0 }}>
          <Box sx={{ p: 3 }}>
            <Typography variant="h5" fontWeight="600">Latest Posts</Typography>
          </Box>
          <Box
            sx={{
              display: 'grid',
              gridTemplateColumns: 'repeat(2, 1fr)',
              gap: 3,
            }}
          >
            {blogPosts.slice(0, 6).map((post) => (
              <Box
                key={post.id}
                sx={{
                  cursor: 'pointer',
                  borderRadius: 1,
                  p: 3,
                  '&:hover': { bgcolor: '#f9f9f9' },
                }}
              >
                <Typography variant="caption" color="text.secondary">{post.date}</Typography>
                <Typography
                  variant="h6"
                  fontWeight="600"
                  sx={{ mb: 1, color: 'black', '&:hover': { color: '#16a34a' } }}
                >
                  {post.title}
                </Typography>
                <Typography variant="body2" color="text.secondary" sx={{ mb: 2, lineHeight: 1.6 }}>
                  {post.excerpt}
                </Typography>
                <Button size="small" sx={{ color: '#16a34a', fontWeight: 600 }}>
                  Read full post
                </Button>
              </Box>
            ))}
          </Box>
        </CardContent>
      </Card>
    </Box>
  );

  const PortfolioPage = () =>{
     const { portfolioData, loadExcel } = usePortfolioFromNAV("/portfolio.xlsx");

    useEffect(() => {
      loadExcel();
    }, []);

  return(

    
    <Box component="main" sx={{ flexGrow: 1, p: 3, ml: `${drawerWidth}px` }}>
      {/* Header with download button */}
      <Box sx={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', mb: 4 }}>
        <Typography variant="h4" fontWeight="bold">
          Trailing Returns
        </Typography>
        <Button
          variant="outlined"
          size="small"
          sx={{ textTransform: 'none' }}
        >
          ⬇
        </Button>
      </Box>



      {/* Trailing Returns Table */}
      <Card sx={{ mb: 4 }}>
        <TableContainer>
          <Table size="small">
            <TableHead>
              <TableRow sx={{ bgcolor: "#f8f9fa" }}>
                {tableHeaders.map((header, index) => (
                  <TableCell
                    key={header}
                    align={index === 0 ? "left" : "center"}
                  >
                    {header}
                  </TableCell>
                ))}
              </TableRow>
            </TableHead>
            <TableBody>
              <TableRow hover>
                {rowData.map((value, index) => (
                  <TableCell
                    key={index}
                    align={index === 0 ? "left" : "center"}
                    sx={{
                      fontWeight: index === 0 ? 600 : 500,
                      color: index === 0 ? "inherit" : getColor(value),
                    }}
                  >
                    {value}
                  </TableCell>
                ))}
              </TableRow>
              <TableRow hover>
                {niftyRow.map((value, index) => (
                  <TableCell
                    key={index}
                    align={index === 0 ? "left" : "center"}
                    sx={{
                      fontWeight: index === 0 ? 600 : 500,
                      color: index === 0 ? "inherit" : getColor(value),
                    }}
                  >
                    {value}
                  </TableCell>
                ))}
              </TableRow>
            </TableBody>
          </Table>
        </TableContainer>
        <Box sx={{ p: 2, bgcolor: '#f8f9fa', borderTop: '1px solid #e0e0e0' }}>
          <Typography variant="caption" color="text.secondary">
            Note: Returns above 1 year are annualised.
          </Typography>
        </Box>
      </Card>

      {/* Equity Curve Section */}
      <Card>
        <CardContent>
          <Box sx={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', mb: 3 }}>
            <Box>
              <Typography variant="h5" fontWeight="600" gutterBottom>
                Equity curve
              </Typography>
              <Typography variant="body2" color="text.secondary">
                Live since 2019-01-01 • Reset
              </Typography>
            </Box>
            <Box sx={{ display: 'flex', gap: 2 }}>
              <Typography variant="body2" color="text.secondary">From date</Typography>
              <Typography variant="body2" fontWeight="500">2019-01-01</Typography>
              <Typography variant="body2" color="text.secondary" sx={{ ml: 2 }}>To date</Typography>
              <Typography variant="body2" fontWeight="500">2024-04-24</Typography>
            </Box>
          </Box>

          {/* Combined Chart - Equity Curve + Drawdown */}
          <Box sx={{ height: 500, position: 'relative' }}>
            {/* Upper Chart - Equity Curves */}
            <ResponsiveContainer width="100%" height="75%">
              <LineChart data={portfolioData} margin={{ top: 20, right: 30, left: 40, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#f0f0f0" />
                <XAxis hide />
                <YAxis
                  tick={{ fontSize: 11 }}
                  axisLine={false}
                  tickLine={false}
                  domain={[0, 350]}
                  tickCount={8}
                />
                <Tooltip
                  contentStyle={{
                    backgroundColor: 'white',
                    border: '1px solid #e0e0e0',
                    borderRadius: '8px',
                    fontSize: '12px'
                  }}
                />

                {/* Focused Portfolio Line */}
                <Line
                  type="monotone"
                  dataKey={(entry) => 100 + (entry.cumulative - 100) * 2.5}
                  stroke="#16a34a"
                  strokeWidth={2.5}
                  dot={false}
                  name="Focused"
                />

                {/* NIFTY50 Line */}
                <Line
                  type="monotone"
                  dataKey={(entry) => 100 + (entry.cumulative - 100) * 1.8}
                  stroke="#1976d2"
                  strokeWidth={2}
                  dot={false}
                  name="NIFTY50"
                />
              </LineChart>
            </ResponsiveContainer>

            {/* Lower Chart - Drawdown */}
            <ResponsiveContainer width="100%" height="25%">
              <AreaChart data={portfolioData} margin={{ top: 0, right: 30, left: 40, bottom: 40 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#f0f0f0" />
                <XAxis
                  dataKey="month"
                  tick={{ fontSize: 10 }}
                  angle={-45}
                  textAnchor="end"
                  height={40}
                  axisLine={false}
                  tickLine={false}
                />
                <YAxis
                  tick={{ fontSize: 10 }}
                  axisLine={false}
                  tickLine={false}
                  domain={[-40, 0]}
                  tickCount={5}
                />
                <Tooltip
                  contentStyle={{
                    backgroundColor: 'white',
                    border: '1px solid #e0e0e0',
                    borderRadius: '8px',
                    fontSize: '12px'
                  }}
                />

                {/* Drawdown Area */}
                <Area
                  type="monotone"
                  dataKey={(entry) => Math.min(entry.drawdown, -Math.random() * 35)}
                  stroke="#ff69b4"
                  fill="#ffe0f0"
                  strokeWidth={1.5}
                  fillOpacity={0.7}
                  name="Drawdown %"
                />
              </AreaChart>
            </ResponsiveContainer>
          </Box>
        </CardContent>
      </Card>
    </Box>
  );}

  return (
    <ThemeProvider theme={theme}>
      <Box sx={{ display: 'flex', bgcolor: '#f5f5f5', minHeight: '100vh' }}>
        <Sidebar />
        {activeTab === 'home' ? <HomePage /> : <PortfolioPage />}
      </Box>
    </ThemeProvider>
  );
};

export default PortfolioApp;