"""Контрольный векторизованный расчёт Xt и Xc для того же одношагового ASDConcrete3D с cdf=eta=0."""
import numpy as np

class DenseASDMeasures:
    def __init__(self,op,contract,adjusted,*,points=None):
        assert contract['integration_mode']=='native_single_update_working'
        self.op=None if op is None else op.reshape(-1,6,60)
        if self.op is not None:points=len(self.op)
        assert points is not None and points>0
        self.E=contract['concrete_E_MPa'];self.nu=contract['poisson']
        self.laws={}
        for key in ('T','C'):
            x,y,q=(np.array(adjusted[key+c]) for c in ('e','s','q'))
            plain=np.asarray(contract['uniaxial_tables'][key])
            self.laws[key]=(x,y,q,np.diff(plain[:,0])[np.diff(plain[:,0])>0].min()*1.e-6,abs(np.diff(plain[:,1]))[abs(np.diff(plain[:,1]))>0].min()*1.e-6)
        self.ratio=max(5.,self.laws['C'][1].max()/self.laws['T'][1].max())
        self.prior_strain=np.zeros((points,6));self.effective=np.zeros((points,3,3));self.measures=np.zeros((points,2))
    def law(self,k,x):
        knots,y,q,xtol,ytol=self.laws[k]
        hi=np.searchsorted(knots+xtol,x,side='left').clip(1,len(knots)-1)
        lo=hi-1
        s=(q[hi]-q[lo])/(knots[hi]-knots[lo])
        s=np.where(x>knots[-1]+xtol,np.maximum(0.,s),s)
        return np.maximum(ytol,np.where(x>knots[-1]+xtol,q[-1]+(x-knots[-1])*s,q[lo]+(x-knots[lo])*s))
    def evaluate(self,field):
        strain=np.einsum('pcd,d->pc',self.op,field)
        return self.evaluate_strain(strain)
    def evaluate_strain(self,strain):
        """Принимает шесть восстановленных компонент в каждой точке текущего шага."""
        assert strain.shape==self.prior_strain.shape and np.isfinite(strain).all()
        inc=strain-self.prior_strain;G=self.E/(2*(1+self.nu))
        normal=2*G*inc[:,:3]+(2*G*self.nu/(1-2*self.nu))*inc[:,:3].sum(axis=1)[:,None]
        matrix=self.effective.copy()
        for i in range(3):matrix[:,i,i]+=normal[:,i]
        for i,(l,r) in enumerate(((0,1),(0,2),(1,2)),3):
            matrix[:,l,r]+=G*inc[:,i];matrix[:,r,l]=matrix[:,l,r]
        eig,vec=np.linalg.eigh(matrix)
        alpha=.16/1.32;beta=self.ratio*(1-alpha)-(1+alpha)
        def surface(v):
            tr=v.sum(axis=1);high=v[:,2]
            return (alpha*tr+np.sqrt(1.5*((v-tr[:,None]/3)**2).sum(axis=1))+beta*np.maximum(0.,high)+3*np.minimum(0.,high))/((1-alpha)*self.E)
        excursions=(np.where(eig[:,2]>=self.laws['T'][-1],surface(eig)/self.ratio,0.),surface(np.minimum(eig,0.)))
        scales=[];new=[]
        for i,k in enumerate(('T','C')):
            old=self.measures[:,i];plastic=old-self.law(k,old)/self.E
            trial=np.maximum(old,excursions[i]+plastic)
            denom=self.E*(trial-plastic)
            scales.append(np.divide(self.law(k,trial),denom,out=np.ones_like(denom),where=denom>0))
            new.append(trial)
        eff=eig*np.where(eig>=0,scales[0][:,None],scales[1][:,None])
        stress=(vec*eff[:,None,:])@vec.transpose(0,2,1)
        return strain,stress,np.column_stack(new)
    def commit(self,result):
        self.prior_strain,self.effective,self.measures=result
