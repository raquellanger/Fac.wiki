R Code

setwd("C:/Users/Raquel/Desktop")
library(xlsx)

#Lê todas as absa  
Dados1<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 1)  
Dados2<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 2)  
Dados3<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 3)  
Dados4<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 4)  
Dados5<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 5)  
Dados6<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 6)  
Dados7<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 7)  
Dados8<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 8)  
Dados9<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 9)  
Dados10<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 10)    
Dados11<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 11)  
Dados12<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 12)  
Dados13<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 13)  
Dados14<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 14)    
Dados15<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 15)  
Dados16<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 16)  
Dados17<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 17)  
Dados18<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 18)  
Dados19<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 19)  
Dados20<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 20)  
Dados21<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 21)  
Dados22<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 22)  
Dados23<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 23)  
Dados24<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 24)  
Dados25<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 25)  
Dados26<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 26)  
Dados27<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 27)  
Dados28<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 28)  
Dados29<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 29)  
Dados30<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 30)  
Dados31<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 31)  
Dados32<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 32)  
Dados33<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 33)  
Dados34<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 34)  
Dados35<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 35)  
Dados36<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 36)  
Dados37<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 37)  
Dados38<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 38)  
Dados39<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 39)  
Dados40<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 40)  
Dados41<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 41)  
Dados42<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 42)  
Dados43<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 43)
Dados44<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 44)  
Dados45<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 45)  
Dados46<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 46)  
Dados47<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 47)
Dados48<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 48)  
Dados49<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 49)  
Dados50<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 50)
Dados51<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 51)  
Dados52<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 52)  
Dados53<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 53)  
Dados54<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 54)  
Dados55<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 55)  
Dados56<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 56)
Dados57<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 57)  
Dados58<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 58)  
Dados59<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 59)  
Dados60<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 60)  
Dados61<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 61)  
Dados62<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 62)  
Dados63<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 63)  
Dados64<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 64)  
Dados65<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 65)  
Dados66<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 66)  
Dados67<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 67)  
Dados68<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 68)  
Dados69<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 69)  
Dados70<-read.xlsx("Fac Mensal.xlsx", sheetIndex = 70)  

#Desvendando
c<-list(dim(Dados61),dim(Dados62),dim(Dados63),dim(Dados64),dim(Dados65),dim(Dados66),dim(Dados67),dim(Dados68),dim(Dados69),dim(Dados70), dim(Dados31),dim(Dados32),dim(Dados33),dim(Dados34),dim(Dados35),dim(Dados36),dim(Dados37),dim(Dados38),dim(Dados39),dim(Dados40),dim(Dados41),dim(Dados42),dim(Dados43),dim(Dados44),dim(Dados45),dim(Dados46),dim(Dados47),dim(Dados48),dim(Dados49),dim(Dados50),dim(Dados51),dim(Dados52),dim(Dados53),dim(Dados54),dim(Dados55),dim(Dados56),dim(Dados57),dim(Dados58),dim(Dados59),dim(Dados60),dim(Dados1),dim(Dados2),dim(Dados3),dim(Dados4),dim(Dados5),dim(Dados6),dim(Dados7),dim(Dados8),dim(Dados9),dim(Dados10),dim(Dados11),dim(Dados12),dim(Dados13),dim(Dados14),dim(Dados15),dim(Dados16),dim(Dados17),dim(Dados18),dim(Dados19),dim(Dados20),dim(Dados21),dim(Dados22),dim(Dados23),dim(Dados24),dim(Dados25),dim(Dados26),dim(Dados27),dim(Dados28),dim(Dados29),dim(Dados30))  

Dados1<-Dados1[,-c(12)]  
Dados2<-Dados2[,-c(12)]  
Dados3<-Dados3[,-c(12)]  
Dados4<-Dados4[,-c(12)]  
Dados5<-Dados5[,-c(12)]  
Dados6<-Dados6[,-c(12)]  
Dados7<-Dados7[,-c(12)]  
Dados8<-Dados8[,-c(12)]  
Dados9<-Dados9[,-c(12)]  
Dados10<-Dados10[,-c(12)]    
Dados11<-Dados11[,-c(12)]  
Dados12<-Dados12[,-c(12)]    
Dados13<-Dados13[,-c(12)]  
Dados14<-Dados14[,-c(12)]  
Dados15<-Dados15[,-c(12)]  
Dados16<-Dados16[,-c(12)]  
Dados17<-Dados17[,-c(12)]  
Dados18<-Dados18[,-c(12)]  
Dados19<-Dados19[,-c(12)]  
Dados20<-Dados20[,-c(12)]  
Dados21<-Dados21[,-c(12)]  
Dados22<-Dados22[,-c(12)]  
Dados23<-Dados23[,-c(12)]  
Dados24<-Dados24[,-c(12)]  
Dados25<-Dados25[,-c(12)]  
Dados26<-Dados26[,-c(12)]  
Dados27<-Dados27[,-c(12)]  
Dados28<-Dados28[,-c(12)]  
Dados29<-Dados29[,-c(12)]  
Dados30<-Dados30[,-c(12)]   
Dados31<-Dados31[,-c(12)]   
Dados32<-Dados32[,-c(12)]  
Dados33<-Dados33[,-c(12)]  
Dados34<-Dados34[,-c(12)]  
Dados35<-Dados35[,-c(12)]  
Dados36<-Dados36[,-c(12)]  
Dados37<-Dados37[,-c(12)]  
Dados38<-Dados38[,-c(12)]    
Dados39<-Dados39[,-c(12)]  
Dados40<-Dados40[,-c(12)]  
Dados41<-Dados41[,-c(12)]  
Dados42<-Dados42[,-c(12)]  
Dados43<-Dados43[,-c(12)]  
Dados44<-Dados44[,-c(12)]  
Dados45<-Dados45[,-c(12)]  
  
#Organizando os titulos
names(Dados1)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO", "Devoluções", "Observações")  
names(Dados2)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados3)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados4)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados5)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados6)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados7)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados8)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados9)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                 "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados10)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados11)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados12)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados13)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados14)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")
names(Dados15)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")
names(Dados16)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")
names(Dados17)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")
names(Dados18)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")
names(Dados19)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")
names(Dados20)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")
names(Dados21)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados22)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados23)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados24)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                  "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados25)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados26)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados27)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados28)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados29)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados30)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  

names(Dados31)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados32)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados33)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados34)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados35)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados36)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados37)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados38)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados39)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados40)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados41)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados42)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados43)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados44)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados45)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados46)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados47)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados48)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados49)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados50)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados51)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados52)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados53)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados54)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados55)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados56)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados57)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados58)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados59)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados60)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados61)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados62)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados63)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados64)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados65)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados66)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados67)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados68)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados69)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  
names(Dados70)<- c("Data","UNIMED", "FRANQUIA.CT", "COPART%", "ONCOLOGIA",
                   "BENEF","RECEITA","CUSTO","FRANQUIA.EV", "COPART","REEMBOLSO","Devoluções", "Observações")  

#Unir todas as abas em uma única  
Dados<-rbind(Dados1,
Dados2,
Dados3,
Dados4,
Dados5,
Dados6,
Dados7,
Dados8,
Dados9,
Dados10,
Dados11,
Dados12,
Dados13,
Dados14,
Dados15,
Dados16,
Dados17,
Dados18,
Dados19,
Dados20,
Dados21,
Dados22,
Dados23,
Dados24,
Dados25,
Dados26,
Dados27,
Dados28,
Dados29,
Dados30,
Dados31,
Dados32,
Dados33,
Dados34,
Dados35,
Dados36,
Dados37,
Dados38,
Dados39,
Dados40,
Dados41,
Dados42,
Dados43,
Dados44,
Dados45,
Dados46,
Dados47,
Dados48,
Dados49,
Dados50,
Dados51,
Dados52,
Dados53,
Dados54,
Dados55,
Dados56,
Dados57,
Dados58,
Dados59,
Dados60,
Dados61,
Dados62,
Dados63,
Dados64,
Dados65,
Dados66,
Dados67,
Dados68,
Dados69,
Dados70)  

#Remover bases unidas  
rm(Dados1)
rm(Dados2)
rm(Dados3)
rm(Dados4)
rm(Dados5)
rm(Dados6)
rm(Dados7)
rm(Dados8)
rm(Dados9)
rm(Dados10)
rm(Dados11)
rm(Dados12)
rm(Dados13)
rm(Dados14)
rm(Dados15)
rm(Dados16)
rm(Dados17)
rm(Dados18)
rm(Dados19)
rm(Dados20)
rm(Dados21)
rm(Dados22)
rm(Dados23)
rm(Dados24)
rm(Dados25)
rm(Dados26)
rm(Dados27)
rm(Dados28)
rm(Dados29)
rm(Dados30)
rm(Dados31)
rm(Dados32)
rm(Dados33)
rm(Dados34)
rm(Dados35)
rm(Dados36)
rm(Dados37)
rm(Dados38)
rm(Dados39)
rm(Dados40)
rm(Dados41)
rm(Dados42)
rm(Dados43)
rm(Dados44)
rm(Dados45)
rm(Dados46)
rm(Dados47)
rm(Dados48)
rm(Dados49)
rm(Dados50)
rm(Dados51)
rm(Dados52)
rm(Dados53)
rm(Dados54)
rm(Dados55)
rm(Dados56)
rm(Dados57)
rm(Dados58)
rm(Dados59)
rm(Dados60)
rm(Dados61)
rm(Dados62)
rm(Dados63)
rm(Dados64)
rm(Dados65)
rm(Dados66)
rm(Dados67)
rm(Dados68)
rm(Dados69)
rm(Dados70)
rm(a,b,c)  


Observações<-Dados  
Observações<-Observações[,-c(2:12)]  
Dados<-Dados[,-13]  
write.csv2(Observações,"Observações.csv")  
write.csv2(Dados,"Dados.csv")  