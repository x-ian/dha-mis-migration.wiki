# Dump from Access

## Post prep

```bash
sed -i.bak 's/-0.00/0.00/g'  obs.csv   
sed -i.bak 's/5.0e-03/0.00/g'  obs.csv   
sed -i.bak 's/9.9e-03/0.00/g'  obs.csv   
sed -i.bak 's/3.0e-03/0.00/g'  obs.csv   
sed -i.bak 's/2.0e-03/0.00/g'  obs.csv 
sed -i.bak 's/7.0e-03/0.00/g'  obs.csv   
sed -i.bak 's/9.69e-03/0.00/g'  obs.csv 
sed -i.bak 's/9.69e-06/0.00/g'  obs.csv 
sed -i.bak 's/8.0e-03/0.00/g'  obs.csv 
sed -i.bak 's/3.52e-03/0.00/g'  obs.csv 
sed -i.bak 's/2.17e-03/0.00/g'  obs.csv 
sed -i.bak 's/9.8e-03/0.00/g'  obs.csv 
sed -i.bak 's/9.0e-03/0.00/g'  obs.csv 
sed -i.bak 's/9.8e-03/0.00/g'  obs.csv 
sed -i.bak 's/1.0e-03/0.00/g'  obs.csv 
sed -i.bak 's/9.0e-03/0.00/g'  obs.csv 
sed -i.bak 's/5.0e-04/0.00/g'  obs.csv 
sed -i.bak 's/387304.0/387304.00/g'  obs.csv 
sed -i.bak 's/133323.0/133323.00/g'  obs.csv 
sed -i.bak 's/133000.0/133000.00/g'  obs.csv 
```