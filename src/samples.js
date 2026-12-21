export const samples={
 forecast:String.raw`root = Dashboard("Revenue forecast", [intro,scenario,growth,base,margin,sales,trend,reset])
intro = Note("Illustrative data. Change the growth assumption or scenario to see the forecast update.")
scenario = Dropdown("Scenario", ["Base","Stretch","Downside"], "Base")
growth = Slider("Expected growth", 0.12, -0.2, 0.5, 0.01, "percent")
base = NumberInput("Forecast baseline", 125000, 1, 10000000, "money")
margin = Metric("Q4 scenario forecast", "ROUND(@base*(1+@growth)*IF(@scenario=\"Stretch\",1.15,IF(@scenario=\"Downside\",0.85,1)),0)", "money")
sales = Table("Quarterly revenue forecast", ["Quarter","Actual","Forecast"], [["Q1",89000,{"formula":"ROUND(#2*@margin/@base,0)"}],["Q2",99000,{"formula":"ROUND(#2*@margin/@base,0)"}],["Q3",110000,{"formula":"ROUND(#2*@margin/@base,0)"}],["Q4",125000,{"formula":"@margin"}]])
trend = Chart("Actual vs forecast", "sales", "line")
reset = Button("Reset assumptions", "reset")`,
 inventory:`root = Dashboard("Inventory reorder desk", [intro,warehouse,target,buffer,trigger,data,compare,reset])
intro = Note("Illustrative inventory. Reorder quantity updates as you edit the stock target or on-hand counts.")
warehouse = TextInput("Warehouse", "Dubai")
target = NumberInput("Stock target", 60, 1, 400, "number")
buffer = Slider("Safety stock buffer", 0.15, 0, 0.5, 0.05, "percent")
trigger = Metric("Replenishment target", "ROUND(@target*(1+@buffer),0)", "number")
data = Table("Reorder by SKU", ["SKU","On hand","Reorder"], [["HD-101",42,{"formula":"MAX(0,@trigger-#2)"}],["HD-202",28,{"formula":"MAX(0,@trigger-#2)"}],["HD-303",71,{"formula":"MAX(0,@trigger-#2)"}],["HD-404",13,{"formula":"MAX(0,@trigger-#2)"}]])
compare = Chart("On hand vs reorder quantity", "data", "column")
reset = Button("Reset stock assumptions", "reset")`,
 budget:`root = Dashboard("Monthly cash planner", [note,income,rent,food,buffer,remaining,data,chart,reset])
note = Note("Illustrative dollars. Edit monthly amounts and the cash reserve to see your available budget.")
income = NumberInput("Net monthly income", 5400, 0, 100000, "money")
rent = NumberInput("Rent and bills", 2350, 0, 100000, "money")
food = NumberInput("Food and transport", 880, 0, 100000, "money")
buffer = Slider("Reserve rate", 0.15, 0, 0.8, 0.01, "percent")
remaining = Metric("Available after reserve", "@income-@rent-@food-@income*@buffer", "money")
data = Table("Where the month goes", ["Category","Monthly amount"], [["Rent and bills",{"formula":"@rent"}],["Food and transport",{"formula":"@food"}],["Reserve",{"formula":"@income*@buffer"}],["Available",{"formula":"@remaining"}]])
chart = Chart("Cash allocation", "data", "bar")
reset = Button("Reset budget inputs", "reset")`
};
export async function* replay(code,signal,delay=210){
 const lines=code.split('\n');
 for(const line of lines){signal?.throwIfAborted();yield line+'\n';if(delay)await new Promise(r=>setTimeout(r,delay));}
}
