"""Import this before drawing: his plots are plain matplotlib (Times New Roman, default colours, light grid, English labels)."""
import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
plt.rcParams.update({'font.family':'Times New Roman','mathtext.fontset':'stix','font.size':12,'axes.titlesize':13,'legend.fontsize':10.5,'axes.grid':True,'grid.color':'#DDDDDD','grid.linewidth':.6,'axes.axisbelow':True})
B,OR,GR,RD,PU='tab:blue','tab:orange','tab:green','tab:red','tab:purple'  # each group keeps one colour in the whole deck
def out(f,path): f.tight_layout(); f.savefig(path,dpi=190); plt.close(f)
